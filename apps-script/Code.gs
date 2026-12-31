/**
 * HỆ THỐNG ĐẶT XE FULL HỆ SINH THÁI GOOGLE (Google Sheets + Apps Script + Calendar + Gmail)
 * File: apps-script/Code.gs
 *
 * Tính năng chính:
 * 1. Khởi tạo tự động 3 sheet: Don_Dat_Xe, Bao_Cao_Doanh_Thu, Cau_Hinh (setupHeThong).
 * 2. Tiếp nhận đơn đặt xe từ Web App (Index.html) hoặc Google Forms.
 * 3. Xác minh đơn hàng bằng Số điện thoại (chuẩn hóa SĐT VN, chống trùng đơn, tra cứu/xác nhận/hủy bằng SĐT + Mã đơn).
 * 4. Kiểm tra trùng lịch cơ bản (Google Calendar + Don_Dat_Xe, hỗ trợ đội 1-5 xe).
 * 5. Tạo/cập nhật/xóa sự kiện Google Calendar tự động và đồng bộ khi sửa trạng thái trên Sheet.
 * 6. Gửi email Gmail cho Admin (kèm link gọi/Zalo xác minh SĐT) và email xác nhận cho khách.
 * 7. Tính tự động Doanh thu - Chi phí - Lợi nhuận bằng công thức Sheet và hàm thống kê.
 */

// ==================== HẰNG SỐ HỆ THỐNG ====================

var SHEET_DON_DAT_XE = 'Don_Dat_Xe';
var SHEET_BAO_CAO = 'Bao_Cao_Doanh_Thu';
var SHEET_CAU_HINH = 'Cau_Hinh';

var HEADERS_DON_DAT_XE = [
  'Ma_Don',               // A (1)
  'Thoi_Gian_Dat',        // B (2)
  'Ho_Ten',               // C (3)
  'SDT',                  // D (4)
  'Email',                // E (5)
  'Ngay_Don',             // F (6)
  'Gio_Don',              // G (7)
  'Diem_Don',             // H (8)
  'Diem_Tra',             // I (9)
  'Loai_Dich_Vu',         // J (10)
  'So_Khach',             // K (11)
  'Ghi_Chu',              // L (12)
  'Trang_Thai',           // M (13)
  'Tai_Xe',               // N (14)
  'Gia_Cuoc',             // O (15)
  'Chi_Phi',              // P (16)
  'Loi_Nhuan',            // Q (17)
  'Calendar_Event_ID',    // R (18)
  'Xac_Minh_SDT',         // S (19)
  'Ghe_Tre_Em',           // T (20)
  'Canh_Bao_Trung_Lich'   // U (21)
];

var COL = {
  MA_DON: 1,
  THOI_GIAN_DAT: 2,
  HO_TEN: 3,
  SDT: 4,
  EMAIL: 5,
  NGAY_DON: 6,
  GIO_DON: 7,
  DIEM_DON: 8,
  DIEM_TRA: 9,
  LOAI_DICH_VU: 10,
  SO_KHACH: 11,
  GHI_CHU: 12,
  TRANG_THAI: 13,
  TAI_XE: 14,
  GIA_CUOC: 15,
  CHI_PHI: 16,
  LOI_NHUAN: 17,
  CALENDAR_EVENT_ID: 18,
  XAC_MINH_SDT: 19,
  GHE_TRE_EM: 20,
  CANH_BAO_TRUNG_LICH: 21
};

var TRANG_THAI_LIST = ['Chờ xác nhận', 'Đã xác nhận', 'Đang chạy', 'Hoàn thành', 'Hủy'];
var LOAI_DICH_VU_LIST = ['Nội đô', 'Sân bay', 'Liên tỉnh'];
var XAC_MINH_SDT_LIST = [
  'Chờ xác minh SĐT',
  'Khách tự xác nhận SĐT',
  'Đã gọi/Zalo xác minh',
  'Sai/Không liên lạc được'
];
var GHE_TRE_EM_LIST = ['Không', 'Có'];

var DEFAULT_CONFIG_ROWS = [
  ['TEN_DICH_VU', 'Xe Dịch Vụ 5 Chỗ (VF 5)', 'Tên dịch vụ hiển thị trên form đặt xe và email'],
  ['EMAIL_ADMIN', 'youremail@gmail.com', 'Email nhận thông báo đơn mới (cần thay bằng email thật)'],
  ['SDT_HOTLINE', '0901234567', 'Số điện thoại/Zalo điều phối hiển thị cho khách hàng'],
  ['CALENDAR_ID', 'primary', 'Nhập primary hoặc ID lịch riêng "Lịch Chạy Xe"'],
  ['SO_CHO_NGOI_XE', '5', 'Tổng số chỗ ngồi của xe (bao gồm 1 tài xế)'],
  ['SO_KHACH_TOI_DA', '4', 'Số hành khách tối đa được đặt (xe 5 chỗ = 4 khách + 1 tài xế)'],
  ['SO_XE_DANG_HOAT_DONG', '1', 'Số xe chạy song song (chỉ cảnh báo trùng lịch khi >= số này)'],
  ['CHAN_KHI_TRUNG_LICH', 'FALSE', 'TRUE: chặn đặt khi kín lịch | FALSE: vẫn nhận và gắn cảnh báo'],
  ['THOI_LUONG_MAC_DINH_PHUT', '120', 'Thời lượng sự kiện mặc định trên Calendar (phút)'],
  ['THOI_LUONG_NOI_DO_PHUT', '90', 'Thời lượng dự kiến chuyến Nội đô (phút)'],
  ['THOI_LUONG_SAN_BAY_PHUT', '120', 'Thời lượng dự kiến chuyến Sân bay (phút)'],
  ['THOI_LUONG_LIEN_TINH_PHUT', '240', 'Thời lượng dự kiến chuyến Liên tỉnh (phút)'],
  ['MUI_GIO', 'Asia/Ho_Chi_Minh', 'Múi giờ hệ thống'],
  ['SDT_ADMIN', '0901234567', 'SĐT Admin vào lịch quản lý (có thể nhập nhiều số cách nhau bằng dấu phẩy; để trống sẽ dùng SDT_HOTLINE)'],
  ['MAT_KHAU_ADMIN', '123456', 'Mật khẩu mở lịch quản lý khi nhập SĐT Admin (NÊN ĐỔI NGAY)']
];

// ==================== MENU & KHỞI TẠO HỆ THỐNG ====================

/**
 * Tự động tạo menu thao tác nhanh khi mở Google Sheets.
 */
function onOpen() {
  try {
    SpreadsheetApp.getUi()
      .createMenu('Quản lý Đặt Xe')
      .addItem('1. Khởi tạo / Cập nhật cấu trúc Sheet', 'setupHeThong')
      .addItem('2. Cài đặt Trigger tự động đồng bộ Sheet', 'caiDatTriggerTuDong')
      .addSeparator()
      .addItem('Đồng bộ Calendar cho dòng đang chọn', 'dongBoLichDongDangChon')
      .addItem('Cập nhật công thức Lợi nhuận toàn bảng', 'capNhatCongThucLoiNhuan')
      .addItem('Xem nhanh thống kê tháng hiện tại', 'hienThiThongKeNhanh')
      .addToUi();
  } catch (err) {
    Logger.log('onOpen error: ' + err.message);
  }
}

/**
 * Khởi tạo hoặc chuẩn hóa cấu trúc 3 sheet: Don_Dat_Xe, Bao_Cao_Doanh_Thu, Cau_Hinh.
 * An toàn khi chạy nhiều lần (không xóa dữ liệu đơn hàng hiện có).
 */
function setupHeThong() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  // 1. Khởi tạo sheet Don_Dat_Xe
  var sheetDon = ss.getSheetByName(SHEET_DON_DAT_XE);
  if (!sheetDon) {
    sheetDon = ss.insertSheet(SHEET_DON_DAT_XE);
  }
  khoiTaoSheetDonDatXe_(sheetDon);

  // 2. Khởi tạo sheet Cau_Hinh
  var sheetCauHinh = ss.getSheetByName(SHEET_CAU_HINH);
  if (!sheetCauHinh) {
    sheetCauHinh = ss.insertSheet(SHEET_CAU_HINH);
  }
  khoiTaoSheetCauHinh_(sheetCauHinh);

  // 3. Khởi tạo sheet Bao_Cao_Doanh_Thu
  var sheetBaoCao = ss.getSheetByName(SHEET_BAO_CAO);
  if (!sheetBaoCao) {
    sheetBaoCao = ss.insertSheet(SHEET_BAO_CAO);
  }
  khoiTaoSheetBaoCao_(sheetBaoCao);

  // Tự động cập nhật lại công thức Lợi nhuận cho các dòng đơn hiện có theo đúng Locale
  capNhatCongThucLoiNhuan();

  // Sắp xếp thứ tự tab chuẩn
  ss.setActiveSheet(sheetDon);
  ss.moveActiveSheet(1);
  ss.setActiveSheet(sheetBaoCao);
  ss.moveActiveSheet(2);
  ss.setActiveSheet(sheetCauHinh);
  ss.moveActiveSheet(3);
  ss.setActiveSheet(sheetDon);

  Logger.log('Đã khởi tạo xong hệ thống đặt xe.');
  try {
    SpreadsheetApp.getUi().alert(
      'Khởi tạo thành công!\n\n' +
      'Vui lòng mở tab "Cau_Hinh" để cập nhật EMAIL_ADMIN, SDT_HOTLINE và CALENDAR_ID trước khi vận hành.'
    );
  } catch (e) {
    // Chạy từ trình soạn thảo Apps Script không có UI thì bỏ qua alert
  }
}

function khoiTaoSheetDonDatXe_(sheet) {
  // Đảm bảo đủ số cột
  if (sheet.getMaxColumns() < HEADERS_DON_DAT_XE.length) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), HEADERS_DON_DAT_XE.length - sheet.getMaxColumns());
  }

  var headerRange = sheet.getRange(1, 1, 1, HEADERS_DON_DAT_XE.length);
  headerRange.setValues([HEADERS_DON_DAT_XE]);
  headerRange
    .setFontWeight('bold')
    .setBackground('#0f766e')
    .setFontColor('#ffffff')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(1, 34);
  sheet.setFrozenRows(1);

  // Định dạng cột dạng Text để không mất số 0 đầu SĐT hoặc lệch format ngày/giờ
  var maxRows = Math.max(sheet.getMaxRows(), 500);
  sheet.getRange(2, COL.MA_DON, maxRows - 1, 1).setNumberFormat('@');
  sheet.getRange(2, COL.SDT, maxRows - 1, 1).setNumberFormat('@');
  sheet.getRange(2, COL.NGAY_DON, maxRows - 1, 1).setNumberFormat('@');
  sheet.getRange(2, COL.GIO_DON, maxRows - 1, 1).setNumberFormat('@');
  sheet.getRange(2, COL.CALENDAR_EVENT_ID, maxRows - 1, 1).setNumberFormat('@');

  // Định dạng số lượng & tiền tệ
  sheet.getRange(2, COL.SO_KHACH, maxRows - 1, 1).setNumberFormat('0');
  sheet.getRange(2, COL.GIA_CUOC, maxRows - 1, 3).setNumberFormat('#,##0');

  // Dropdown Data Validation
  var ruleDichVu = SpreadsheetApp.newDataValidation()
    .requireValueInList(LOAI_DICH_VU_LIST, true)
    .setAllowInvalid(false)
    .build();
  sheet.getRange(2, COL.LOAI_DICH_VU, maxRows - 1, 1).setDataValidation(ruleDichVu);

  var ruleTrangThai = SpreadsheetApp.newDataValidation()
    .requireValueInList(TRANG_THAI_LIST, true)
    .setAllowInvalid(false)
    .build();
  sheet.getRange(2, COL.TRANG_THAI, maxRows - 1, 1).setDataValidation(ruleTrangThai);

  var ruleXacMinh = SpreadsheetApp.newDataValidation()
    .requireValueInList(XAC_MINH_SDT_LIST, true)
    .setAllowInvalid(true)
    .build();
  sheet.getRange(2, COL.XAC_MINH_SDT, maxRows - 1, 1).setDataValidation(ruleXacMinh);

  var ruleGheTreEm = SpreadsheetApp.newDataValidation()
    .requireValueInList(GHE_TRE_EM_LIST, true)
    .setAllowInvalid(true)
    .build();
  sheet.getRange(2, COL.GHE_TRE_EM, maxRows - 1, 1).setDataValidation(ruleGheTreEm);

  // Định dạng màu trực quan cho cột Trạng thái
  var statusRange = sheet.getRange(2, COL.TRANG_THAI, maxRows - 1, 1);
  var rules = [
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('Chờ xác nhận').setBackground('#fef3c7').setFontColor('#92400e').setRanges([statusRange]).build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('Đã xác nhận').setBackground('#dbeafe').setFontColor('#1e40af').setRanges([statusRange]).build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('Đang chạy').setBackground('#e0e7ff').setFontColor('#3730a3').setRanges([statusRange]).build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('Hoàn thành').setBackground('#dcfce7').setFontColor('#166534').setRanges([statusRange]).build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('Hủy').setBackground('#fee2e2').setFontColor('#991b1b').setRanges([statusRange]).build()
  ];
  sheet.setConditionalFormatRules(rules);

  // Độ rộng cột hợp lý
  var widths = [150, 145, 160, 115, 180, 105, 75, 220, 220, 105, 80, 240, 130, 130, 115, 115, 120, 190, 165, 95, 175];
  for (var i = 0; i < widths.length; i++) {
    sheet.setColumnWidth(i + 1, widths[i]);
  }
}

function khoiTaoSheetCauHinh_(sheet) {
  sheet.getRange(1, 1, 1, 3)
    .setValues([['Tham_So', 'Gia_Tri', 'Mo_Ta']])
    .setFontWeight('bold')
    .setBackground('#1e293b')
    .setFontColor('#ffffff');
  sheet.setFrozenRows(1);

  // Đọc các khóa hiện có để không ghi đè cấu hình người dùng đã sửa
  var existingKeys = {};
  var lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    var existing = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (var i = 0; i < existing.length; i++) {
      var k = String(existing[i][0] || '').trim();
      if (k) existingKeys[k] = true;
    }
  }

  var rowsToAdd = [];
  for (var j = 0; j < DEFAULT_CONFIG_ROWS.length; j++) {
    if (!existingKeys[DEFAULT_CONFIG_ROWS[j][0]]) {
      rowsToAdd.push(DEFAULT_CONFIG_ROWS[j]);
    }
  }
  if (rowsToAdd.length > 0) {
    var startRow = Math.max(2, sheet.getLastRow() + 1);
    sheet.getRange(startRow, 1, rowsToAdd.length, 3).setNumberFormat('@').setValues(rowsToAdd);
  }

  sheet.setColumnWidth(1, 240);
  sheet.setColumnWidth(2, 260);
  sheet.setColumnWidth(3, 420);
}

function khoiTaoSheetBaoCao_(sheet) {
  sheet.clearContents();
  sheet.clearFormats();

  // Tự động chọn dấu phân cách tham số công thức theo Locale của bảng tính (';' cho vi_VN, ',' cho en_US)
  var sep = layDauPhanCachCongThuc_(sheet.getParent());

  // --- PHẦN A: KPI TỔNG QUAN ---
  sheet.getRange('A1:C1')
    .setValues([['CHỈ SỐ TỔNG QUAN (TOÀN THỜI GIAN)', 'GIÁ TRỊ', 'GHI CHÚ']])
    .setFontWeight('bold')
    .setBackground('#0f766e')
    .setFontColor('#ffffff');

  var kpiRows = [
    ['Tổng số cuốc đã nhận', '=COUNTA(Don_Dat_Xe!A2:A)', 'Tất cả đơn trong Don_Dat_Xe'],
    ['Cuốc chờ xác nhận', '=COUNTIF(Don_Dat_Xe!M2:M' + sep + ' "Chờ xác nhận")', 'Cần gọi/Zalo xác minh SĐT'],
    ['Cuốc đã xác nhận / đang chạy', '=COUNTIF(Don_Dat_Xe!M2:M' + sep + ' "Đã xác nhận")+COUNTIF(Don_Dat_Xe!M2:M' + sep + ' "Đang chạy")', 'Chuyến sắp/đang phục vụ'],
    ['Cuốc hoàn thành', '=COUNTIF(Don_Dat_Xe!M2:M' + sep + ' "Hoàn thành")', 'Tính vào doanh thu thực nhận'],
    ['Cuốc hủy', '=COUNTIF(Don_Dat_Xe!M2:M' + sep + ' "Hủy")', 'Không tính vào doanh thu'],
    ['Tỷ lệ hoàn thành', '=IFERROR(B5/B2' + sep + ' 0)', 'Hoàn thành / Tổng cuốc'],
    ['Tổng doanh thu (Hoàn thành)', '=SUMIF(Don_Dat_Xe!M2:M' + sep + ' "Hoàn thành"' + sep + ' Don_Dat_Xe!O2:O)', 'VNĐ'],
    ['Tổng chi phí (Hoàn thành)', '=SUMIF(Don_Dat_Xe!M2:M' + sep + ' "Hoàn thành"' + sep + ' Don_Dat_Xe!P2:P)', 'Sạc/xăng, cầu đường, bến bãi'],
    ['Tổng lợi nhuận ròng', '=SUM(Don_Dat_Xe!Q2:Q)', 'Doanh thu - Chi phí'],
    ['Lợi nhuận TB / cuốc hoàn thành', '=IFERROR(B10/B5' + sep + ' 0)', 'VNĐ / chuyến']
  ];
  sheet.getRange(2, 1, kpiRows.length, 3).setValues(kpiRows);
  sheet.getRange('B2:B6').setNumberFormat('#,##0');
  sheet.getRange('B7').setNumberFormat('0.0%');
  sheet.getRange('B8:B11').setNumberFormat('#,##0 "₫"');
  sheet.getRange('A10:B10').setFontWeight('bold').setBackground('#dcfce7');

  // --- PHẦN B: BẢNG TỔNG HỢP THEO THÁNG ---
  var currentYear = new Date().getFullYear();
  sheet.getRange('A13:G13')
    .merge()
    .setValue('TỔNG HỢP DOANH THU - CHI PHÍ - LỢI NHUẬN THEO THÁNG (NĂM ' + currentYear + ')')
    .setFontWeight('bold')
    .setBackground('#1e293b')
    .setFontColor('#ffffff');

  sheet.getRange('A14:G14')
    .setValues([['Thang', 'Tong_Cuoc', 'Hoan_Thanh', 'Huy', 'Doanh_Thu', 'Chi_Phi', 'Loi_Nhuan_Rong']])
    .setFontWeight('bold')
    .setBackground('#e2e8f0');

  var monthRows = [];
  for (var m = 1; m <= 12; m++) {
    var rowNum = 14 + m; // 15..26
    var mm = m < 10 ? '0' + m : String(m);
    var ym = currentYear + '-' + mm;
    monthRows.push([
      ym,
      '=COUNTIFS(Don_Dat_Xe!$F$2:$F' + sep + ' A' + rowNum + '&"*")',
      '=COUNTIFS(Don_Dat_Xe!$F$2:$F' + sep + ' A' + rowNum + '&"*"' + sep + ' Don_Dat_Xe!$M$2:$M' + sep + ' "Hoàn thành")',
      '=COUNTIFS(Don_Dat_Xe!$F$2:$F' + sep + ' A' + rowNum + '&"*"' + sep + ' Don_Dat_Xe!$M$2:$M' + sep + ' "Hủy")',
      '=SUMIFS(Don_Dat_Xe!$O$2:$O' + sep + ' Don_Dat_Xe!$F$2:$F' + sep + ' A' + rowNum + '&"*"' + sep + ' Don_Dat_Xe!$M$2:$M' + sep + ' "Hoàn thành")',
      '=SUMIFS(Don_Dat_Xe!$P$2:$P' + sep + ' Don_Dat_Xe!$F$2:$F' + sep + ' A' + rowNum + '&"*"' + sep + ' Don_Dat_Xe!$M$2:$M' + sep + ' "Hoàn thành")',
      '=SUMIFS(Don_Dat_Xe!$Q$2:$Q' + sep + ' Don_Dat_Xe!$F$2:$F' + sep + ' A' + rowNum + '&"*"' + sep + ' Don_Dat_Xe!$M$2:$M' + sep + ' "Hoàn thành")'
    ]);
  }
  sheet.getRange(15, 1, 12, 1).setNumberFormat('@');
  sheet.getRange(15, 1, 12, 7).setValues(monthRows);

  // Dòng tổng cộng năm (Hàng 27)
  sheet.getRange('A27:G27')
    .setValues([[
      'TỔNG NĂM ' + currentYear,
      '=SUM(B15:B26)',
      '=SUM(C15:C26)',
      '=SUM(D15:D26)',
      '=SUM(E15:E26)',
      '=SUM(F15:F26)',
      '=SUM(G15:G26)'
    ]])
    .setFontWeight('bold')
    .setBackground('#f1f5f9');

  sheet.getRange('B15:D27').setNumberFormat('#,##0');
  sheet.getRange('E15:G27').setNumberFormat('#,##0 "₫"');

  // --- PHẦN C: THỐNG KÊ THEO NGÀY BẰNG QUERY ---
  sheet.getRange('A29:E29')
    .merge()
    .setValue('CHI TIẾT DOANH THU THEO NGÀY ĐÓN (CHỈ TÍNH CUỐC HOÀN THÀNH)')
    .setFontWeight('bold')
    .setBackground('#334155')
    .setFontColor('#ffffff');

  sheet.getRange('A30').setFormula(
    '=IFERROR(QUERY(Don_Dat_Xe!A1:Q' + sep +
    ' "SELECT F, COUNT(A), SUM(O), SUM(P), SUM(Q) WHERE M = \'Hoàn thành\' GROUP BY F ORDER BY F DESC LABEL F \'Ngày đón\', COUNT(A) \'Số cuốc HT\', SUM(O) \'Doanh thu\', SUM(P) \'Chi phí\', SUM(Q) \'Lợi nhuận\'"' + sep +
    ' 1)' + sep + ' "Chưa có dữ liệu hoàn thành")'
  );

  sheet.setColumnWidth(1, 240);
  sheet.setColumnWidth(2, 130);
  sheet.setColumnWidth(3, 130);
  sheet.setColumnWidth(4, 110);
  sheet.setColumnWidth(5, 150);
  sheet.setColumnWidth(6, 150);
  sheet.setColumnWidth(7, 160);
}

// ==================== WEB APP ENTRYPOINT ====================

/**
 * Phục vụ giao diện đặt xe Web App (nhúng được vào Google Sites).
 */
function doGet() {
  var cfg = docCauHinh_();
  var template = HtmlService.createTemplateFromFile('Index');
  return template
    .evaluate()
    .setTitle(cfg.TEN_DICH_VU + ' — Đặt xe trực tuyến')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Trả cấu hình công khai an toàn cho giao diện Index.html (không lộ Email Admin / Calendar ID).
 */
function layCauHinhCongKhai() {
  var cfg = docCauHinh_();
  return {
    tenDichVu: cfg.TEN_DICH_VU,
    sdtHotline: cfg.SDT_HOTLINE,
    soChoNgoiXe: cfg.SO_CHO_NGOI_XE,
    soKhachToiDa: cfg.SO_KHACH_TOI_DA,
    chanKhiTrungLich: cfg.CHAN_KHI_TRUNG_LICH,
    loaiDichVuOptions: LOAI_DICH_VU_LIST,
    // Thời lượng dự kiến theo từng loại dịch vụ để giao diện hiển thị giờ kết thúc ước tính
    thoiLuongTheoDichVu: {
      'Nội đô': cfg.THOI_LUONG_NOI_DO_PHUT,
      'Sân bay': cfg.THOI_LUONG_SAN_BAY_PHUT,
      'Liên tỉnh': cfg.THOI_LUONG_LIEN_TINH_PHUT
    }
  };
}

// ==================== ĐỌC CẤU HÌNH & CHUẨN HÓA DỮ LIỆU ====================

function docCauHinh_() {
  var defaults = {
    TEN_DICH_VU: 'Xe Dịch Vụ 5 Chỗ (VF 5)',
    EMAIL_ADMIN: '',
    SDT_HOTLINE: '0901234567',
    CALENDAR_ID: 'primary',
    SO_CHO_NGOI_XE: 5,
    SO_KHACH_TOI_DA: 4,
    SO_XE_DANG_HOAT_DONG: 1,
    CHAN_KHI_TRUNG_LICH: false,
    THOI_LUONG_MAC_DINH_PHUT: 120,
    THOI_LUONG_NOI_DO_PHUT: 90,
    THOI_LUONG_SAN_BAY_PHUT: 120,
    THOI_LUONG_LIEN_TINH_PHUT: 240,
    MUI_GIO: 'Asia/Ho_Chi_Minh',
    SDT_ADMIN: '0901234567',
    MAT_KHAU_ADMIN: '123456'
  };

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_CAU_HINH);
  if (!sheet || sheet.getLastRow() < 2) {
    return defaults;
  }

  var rawMap = {};
  var values = sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getDisplayValues();
  for (var i = 0; i < values.length; i++) {
    var key = String(values[i][0] || '').trim();
    var val = String(values[i][1] || '').trim();
    if (key) rawMap[key] = val;
  }

  // Hỗ trợ tên khóa tương thích (SO_GHE_TOI_DA, THOI_LUONG_CHUYEN_MAC_DINH)
  var soKhachRaw = rawMap.SO_KHACH_TOI_DA || rawMap.SO_GHE_TOI_DA;
  var thoiLuongRaw = rawMap.THOI_LUONG_MAC_DINH_PHUT || rawMap.THOI_LUONG_CHUYEN_MAC_DINH;

  return {
    TEN_DICH_VU: rawMap.TEN_DICH_VU || defaults.TEN_DICH_VU,
    EMAIL_ADMIN: rawMap.EMAIL_ADMIN || defaults.EMAIL_ADMIN,
    SDT_HOTLINE: rawMap.SDT_HOTLINE || defaults.SDT_HOTLINE,
    CALENDAR_ID: rawMap.CALENDAR_ID || defaults.CALENDAR_ID,
    SO_CHO_NGOI_XE: toPositiveInt_(rawMap.SO_CHO_NGOI_XE, defaults.SO_CHO_NGOI_XE),
    SO_KHACH_TOI_DA: toPositiveInt_(soKhachRaw, defaults.SO_KHACH_TOI_DA),
    SO_XE_DANG_HOAT_DONG: toPositiveInt_(rawMap.SO_XE_DANG_HOAT_DONG, defaults.SO_XE_DANG_HOAT_DONG),
    CHAN_KHI_TRUNG_LICH: String(rawMap.CHAN_KHI_TRUNG_LICH || '').toUpperCase() === 'TRUE',
    THOI_LUONG_MAC_DINH_PHUT: toPositiveInt_(thoiLuongRaw, defaults.THOI_LUONG_MAC_DINH_PHUT),
    THOI_LUONG_NOI_DO_PHUT: toPositiveInt_(rawMap.THOI_LUONG_NOI_DO_PHUT, defaults.THOI_LUONG_NOI_DO_PHUT),
    THOI_LUONG_SAN_BAY_PHUT: toPositiveInt_(rawMap.THOI_LUONG_SAN_BAY_PHUT, defaults.THOI_LUONG_SAN_BAY_PHUT),
    THOI_LUONG_LIEN_TINH_PHUT: toPositiveInt_(rawMap.THOI_LUONG_LIEN_TINH_PHUT, defaults.THOI_LUONG_LIEN_TINH_PHUT),
    MUI_GIO: chuanHoaMuiGio_(rawMap.MUI_GIO || defaults.MUI_GIO),
    SDT_ADMIN: rawMap.SDT_ADMIN || rawMap.SDT_HOTLINE || defaults.SDT_ADMIN,
    MAT_KHAU_ADMIN: rawMap.MAT_KHAU_ADMIN || rawMap.MA_PIN_ADMIN || defaults.MAT_KHAU_ADMIN
  };
}

/**
 * Chuẩn hóa số điện thoại Việt Nam về định dạng 10 chữ số bắt đầu bằng 0 (VD: 0912345678).
 * Trả về chuỗi rỗng nếu không hợp lệ.
 */
function chuanHoaSDT(rawPhone) {
  var cleaned = String(rawPhone || '').replace(/[\s.\-()]/g, '');
  if (cleaned.indexOf('+84') === 0) {
    cleaned = '0' + cleaned.slice(3);
  } else if (cleaned.indexOf('84') === 0 && cleaned.length === 11) {
    cleaned = '0' + cleaned.slice(2);
  }
  if (/^0(3|5|7|8|9)\d{8}$/.test(cleaned)) {
    return cleaned;
  }
  return '';
}

function layThoiLuongPhut_(loaiDichVu, cfg) {
  if (loaiDichVu === 'Nội đô') return cfg.THOI_LUONG_NOI_DO_PHUT;
  if (loaiDichVu === 'Sân bay') return cfg.THOI_LUONG_SAN_BAY_PHUT;
  if (loaiDichVu === 'Liên tỉnh') return cfg.THOI_LUONG_LIEN_TINH_PHUT;
  return cfg.THOI_LUONG_MAC_DINH_PHUT;
}

function parseNgayGio_(ngayDon, gioDon) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(ngayDon) || !/^\d{2}:\d{2}$/.test(gioDon)) {
    return null;
  }
  var dParts = ngayDon.split('-');
  var tParts = gioDon.split(':');
  var year = Number(dParts[0]);
  var month = Number(dParts[1]) - 1;
  var day = Number(dParts[2]);
  var hour = Number(tParts[0]);
  var minute = Number(tParts[1]);
  var dt = new Date(year, month, day, hour, minute, 0, 0);
  if (
    isNaN(dt.getTime()) ||
    dt.getFullYear() !== year ||
    dt.getMonth() !== month ||
    dt.getDate() !== day
  ) {
    return null;
  }
  return dt;
}

// ==================== KIỂM TRA TRÙNG LỊCH CƠ BẢN ====================

/**
 * Kiểm tra khung giờ đón có bị trùng lịch trên Google Calendar và bảng Don_Dat_Xe không.
 * Hỗ trợ đội xe từ 1 đến nhiều xe thông qua SO_XE_DANG_HOAT_DONG.
 * Không trả về thông tin cá nhân của khách hàng khác để đảm bảo bảo mật.
 */
function kiemTraTrungLich(ngayDon, gioDon, loaiDichVu) {
  try {
    var cfg = docCauHinh_();
    var startTime = parseNgayGio_(String(ngayDon || '').trim(), String(gioDon || '').trim());
    if (!startTime) {
      return {
        ok: false,
        trungLich: false,
        soCuocTrung: 0,
        soXeHoatDong: cfg.SO_XE_DANG_HOAT_DONG,
        chanDatXe: false,
        thoiLuongPhut: cfg.THOI_LUONG_MAC_DINH_PHUT,
        thongBao: 'Ngày hoặc giờ đón chưa đúng định dạng.'
      };
    }

    var durationMin = layThoiLuongPhut_(loaiDichVu, cfg);
    var endTime = new Date(startTime.getTime() + durationMin * 60000);

    // 1. Kiểm tra trên Google Calendar
    var matchedCalIds = {};
    var calendarOverlapCount = 0;
    try {
      var calendar = layCalendar_(cfg);
      if (calendar) {
        var events = calendar.getEvents(startTime, endTime);
        for (var i = 0; i < events.length; i++) {
          var ev = events[i];
          var title = String(ev.getTitle() || '');
          // Bỏ qua sự kiện đã gắn nhãn hủy hoặc sự kiện cả ngày không phải chuyến xe
          if (title.indexOf('[HỦY]') === 0 || ev.isAllDayEvent()) {
            continue;
          }
          matchedCalIds[ev.getId()] = true;
          calendarOverlapCount++;
        }
      }
    } catch (calErr) {
      Logger.log('Cảnh báo khi đọc Google Calendar: ' + calErr.message);
    }

    // 2. Kiểm tra chéo trên sheet Don_Dat_Xe (chỉ đếm thêm các đơn chưa nằm trong matchedCalIds)
    var extraSheetOverlapCount = 0;
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_DON_DAT_XE);
    if (sheet && sheet.getLastRow() >= 2) {
      var rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, HEADERS_DON_DAT_XE.length).getDisplayValues();
      for (var r = 0; r < rows.length; r++) {
        var trangThai = String(rows[r][COL.TRANG_THAI - 1] || '').trim();
        if (trangThai === 'Hủy' || trangThai === 'Hoàn thành') {
          continue;
        }
        var evId = String(rows[r][COL.CALENDAR_EVENT_ID - 1] || '').trim();
        if (evId && matchedCalIds[evId]) {
          continue;
        }
        var rowStart = parseNgayGio_(rows[r][COL.NGAY_DON - 1], rows[r][COL.GIO_DON - 1]);
        if (!rowStart) continue;
        var rowDuration = layThoiLuongPhut_(rows[r][COL.LOAI_DICH_VU - 1], cfg);
        var rowEnd = new Date(rowStart.getTime() + rowDuration * 60000);

        if (rowStart < endTime && rowEnd > startTime) {
          extraSheetOverlapCount++;
        }
      }
    }

    var totalOverlap = calendarOverlapCount + extraSheetOverlapCount;
    var trungLich = totalOverlap >= cfg.SO_XE_DANG_HOAT_DONG;
    var chanDatXe = trungLich && cfg.CHAN_KHI_TRUNG_LICH;

    var thongBao = '';
    if (trungLich) {
      thongBao = chanDatXe
        ? 'Khung giờ ' + gioDon + ' ngày ' + ngayDon + ' hiện đã kín lịch (' + totalOverlap + '/' + cfg.SO_XE_DANG_HOAT_DONG + ' xe). Vui lòng chọn giờ khác hoặc gọi hotline ' + cfg.SDT_HOTLINE + '.'
        : 'Lưu ý: Khung giờ ' + gioDon + ' ngày ' + ngayDon + ' đã có ' + totalOverlap + ' lịch chạy trùng. Bạn vẫn có thể gửi yêu cầu để điều phối kiểm tra và xác nhận lại qua SĐT.';
    } else {
      thongBao = 'Khung giờ ' + gioDon + ' ngày ' + ngayDon + ' đang trống lịch.';
    }

    return {
      ok: true,
      trungLich: trungLich,
      soCuocTrung: totalOverlap,
      soXeHoatDong: cfg.SO_XE_DANG_HOAT_DONG,
      chanDatXe: chanDatXe,
      thoiLuongPhut: durationMin,
      thongBao: thongBao
    };
  } catch (err) {
    Logger.log('kiemTraTrungLich error: ' + err.message);
    return {
      ok: false,
      trungLich: false,
      soCuocTrung: 0,
      soXeHoatDong: 1,
      chanDatXe: false,
      thoiLuongPhut: 120,
      thongBao: 'Không thể kiểm tra lịch lúc này, đơn vẫn có thể tiếp nhận để điều phối xác nhận.'
    };
  }
}

// ==================== XỬ LÝ NHẬN ĐƠN ĐẶT XE ====================

/**
 * Tiếp nhận đơn đặt xe từ Index.html, kiểm tra hợp lệ, chống ghi trùng,
 * tạo sự kiện Calendar, lưu Google Sheets và gửi Gmail.
 */
function xuLyDatXe(formData) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    return {
      ok: false,
      thongBao: 'Hệ thống đang xử lý nhiều yêu cầu cùng lúc. Vui lòng thử bấm đặt xe lại sau vài giây.'
    };
  }

  try {
    if (!formData || typeof formData !== 'object') {
      return { ok: false, thongBao: 'Dữ liệu đặt xe không hợp lệ.' };
    }

    var cfg = docCauHinh_();
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_DON_DAT_XE);
    if (!sheet) {
      setupHeThong();
      sheet = ss.getSheetByName(SHEET_DON_DAT_XE);
    }

    // 1. Trích xuất & làm sạch dữ liệu
    var hoTen = String(formData.hoTen || '').trim();
    var sdt = chuanHoaSDT(formData.sdt);
    var xacNhanSdt = formData.xacNhanSdt !== undefined ? chuanHoaSDT(formData.xacNhanSdt) : sdt;
    var email = String(formData.email || '').trim();
    var ngayDon = String(formData.ngayDon || '').trim();
    var gioDon = String(formData.gioDon || '').trim();
    var diemDon = String(formData.diemDon || '').trim();
    var diemTra = String(formData.diemTra || '').trim();
    var loaiDichVu = String(formData.loaiDichVu || 'Nội đô').trim();
    var soKhach = parseInt(formData.soKhach, 10);
    var coTreEmDuoi10 = formData.coTreEmDuoi10 === true || formData.coTreEmDuoi10 === 'true';
    var dongYHopDongDienTu = formData.dongYHopDongDienTu === true || formData.dongYHopDongDienTu === 'true';
    var ghiChu = String(formData.ghiChu || '').trim();

    // 2. Xác thực nghiệp vụ
    if (hoTen.length < 2) {
      return { ok: false, thongBao: 'Vui lòng nhập đầy đủ Họ và tên (tối thiểu 2 ký tự).' };
    }
    if (!sdt) {
      return { ok: false, thongBao: 'Số điện thoại không hợp lệ. Vui lòng nhập SĐT di động Việt Nam 10 chữ số (VD: 0912345678).' };
    }
    if (xacNhanSdt !== sdt) {
      return { ok: false, thongBao: 'Số điện thoại nhập lại không khớp. Vui lòng kiểm tra kỹ vì SĐT dùng để xác minh đơn hàng.' };
    }
    if (email && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
      return { ok: false, thongBao: 'Địa chỉ Email chưa đúng định dạng.' };
    }

    var startTime = parseNgayGio_(ngayDon, gioDon);
    if (!startTime) {
      return { ok: false, thongBao: 'Ngày đón hoặc giờ đón không hợp lệ.' };
    }
    // Không cho đặt thời điểm đã qua hơn 5 phút
    if (startTime.getTime() < Date.now() - 5 * 60000) {
      return { ok: false, thongBao: 'Thời gian đón đã ở trong quá khứ. Vui lòng chọn ngày/giờ đón mới.' };
    }

    if (diemDon.length < 3 || diemTra.length < 3) {
      return { ok: false, thongBao: 'Vui lòng nhập rõ Điểm đón và Điểm trả.' };
    }
    if (LOAI_DICH_VU_LIST.indexOf(loaiDichVu) === -1) {
      loaiDichVu = 'Nội đô';
    }
    if (isNaN(soKhach) || soKhach < 1) {
      return { ok: false, thongBao: 'Số hành khách phải từ 1 người trở lên.' };
    }
    if (soKhach > cfg.SO_KHACH_TOI_DA) {
      return {
        ok: false,
        thongBao:
          'Vượt quá sức chứa hợp pháp! Xe ' + cfg.SO_CHO_NGOI_XE +
          ' chỗ chỉ chở tối đa ' + cfg.SO_KHACH_TOI_DA + ' hành khách (+ 1 tài xế = ' +
          cfg.SO_CHO_NGOI_XE + ' người, tính cả trẻ em). Vui lòng giảm số khách hoặc liên hệ hotline ' +
          cfg.SDT_HOTLINE + ' để sắp xếp xe lớn hơn.'
      };
    }
    if (!dongYHopDongDienTu) {
      return {
        ok: false,
        thongBao: 'Vui lòng tick xác nhận thông tin đặt xe chính xác để liên hệ qua SĐT và lập hợp đồng vận tải điện tử khi cần.'
      };
    }

    // 3. Chống gửi trùng đơn từ cùng SĐT trong cùng khung giờ (±30 phút)
    var donTrung = kiemTraDonTrungLap_(sheet, sdt, startTime);
    if (donTrung) {
      return {
        ok: false,
        maDonDaTonTai: donTrung.maDon,
        thongBao:
          'Số điện thoại ' + sdt + ' đã có đơn đặt xe (' + donTrung.maDon + ') vào khung giờ gần tương tự (' +
          donTrung.gioDon + ' ngày ' + donTrung.ngayDon + '). Bạn có thể dùng mục "Tra cứu / Xác minh đơn" để kiểm tra.'
      };
    }

    // 4. Kiểm tra trùng lịch chạy xe
    var checkTrung = kiemTraTrungLich(ngayDon, gioDon, loaiDichVu);
    if (checkTrung.chanDatXe) {
      return {
        ok: false,
        trungLich: true,
        thongBao: checkTrung.thongBao
      };
    }

    // 5. Sinh mã đơn DX-YYYYMMDD-XXX
    var now = new Date();
    var thoiGianDat = Utilities.formatDate(now, cfg.MUI_GIO, 'yyyy-MM-dd HH:mm:ss');
    var maDon = sinhMaDon_(sheet, now, cfg.MUI_GIO);

    // Gộp ghi chú ghế trẻ em (nếu có) để dễ theo dõi trên cả Sheet lẫn Calendar
    var ghiChuTongHop = ghiChu;
    if (coTreEmDuoi10) {
      var nhanTreEm = '[Cần ghế an toàn trẻ em <10 tuổi / <1,35m]';
      ghiChuTongHop = ghiChuTongHop ? nhanTreEm + ' ' + ghiChuTongHop : nhanTreEm;
    }

    var canhBaoTrungLichText = checkTrung.trungLich
      ? 'Cảnh báo: trùng ' + checkTrung.soCuocTrung + ' cuốc'
      : 'Không';

    // 6. Tạo sự kiện Google Calendar
    var endTime = new Date(startTime.getTime() + checkTrung.thoiLuongPhut * 60000);
    var calResult = taoSuKienCalendar_({
      maDon: maDon,
      hoTen: hoTen,
      sdt: sdt,
      email: email,
      diemDon: diemDon,
      diemTra: diemTra,
      loaiDichVu: loaiDichVu,
      soKhach: soKhach,
      coTreEmDuoi10: coTreEmDuoi10,
      ghiChu: ghiChuTongHop,
      canhBaoTrungLich: canhBaoTrungLichText,
      startTime: startTime,
      endTime: endTime,
      sheetUrl: ss.getUrl()
    }, cfg);

    // 7. Ghi dòng mới vào sheet Don_Dat_Xe
    var newRow = sheet.getLastRow() + 1;
    var rowData = [
      maDon,
      thoiGianDat,
      hoTen,
      sdt,
      email,
      ngayDon,
      gioDon,
      diemDon,
      diemTra,
      loaiDichVu,
      soKhach,
      ghiChuTongHop,
      'Chờ xác nhận',
      '',
      '',
      '',
      '', // Công thức Lợi nhuận sẽ đặt ngay bên dưới
      calResult.eventId || '',
      'Chờ xác minh SĐT',
      coTreEmDuoi10 ? 'Có' : 'Không',
      canhBaoTrungLichText
    ];

    // Giữ định dạng Text cho các cột quan trọng trước khi ghi giá trị
    sheet.getRange(newRow, COL.MA_DON).setNumberFormat('@');
    sheet.getRange(newRow, COL.SDT).setNumberFormat('@');
    sheet.getRange(newRow, COL.NGAY_DON).setNumberFormat('@');
    sheet.getRange(newRow, COL.GIO_DON).setNumberFormat('@');
    sheet.getRange(newRow, COL.CALENDAR_EVENT_ID).setNumberFormat('@');

    sheet.getRange(newRow, 1, 1, rowData.length).setValues([rowData]);
    sheet.getRange(newRow, COL.GIA_CUOC, 1, 3).setNumberFormat('#,##0');
    sheet.getRange(newRow, COL.LOI_NHUAN).setFormula(taoCongThucLoiNhuan_(newRow, layDauPhanCachCongThuc_(ss)));

    // 8. Gửi email thông báo cho Admin và Email xác nhận cho khách
    var orderPayload = {
      maDon: maDon,
      thoiGianDat: thoiGianDat,
      hoTen: hoTen,
      sdt: sdt,
      email: email,
      ngayDon: ngayDon,
      gioDon: gioDon,
      diemDon: diemDon,
      diemTra: diemTra,
      loaiDichVu: loaiDichVu,
      soKhach: soKhach,
      coTreEmDuoi10: coTreEmDuoi10,
      ghiChu: ghiChuTongHop,
      canhBaoTrungLich: canhBaoTrungLichText,
      sheetUrl: ss.getUrl(),
      calendarUrl: calResult.calendarUrl || 'https://calendar.google.com/'
    };

    guiEmailThongBaoAdmin_(orderPayload, cfg);
    var daGuiEmailKhach = guiEmailXacNhanKhach_(orderPayload, cfg);

    return {
      ok: true,
      maDon: maDon,
      sdt: sdt,
      ngayDon: ngayDon,
      gioDon: gioDon,
      diemDon: diemDon,
      diemTra: diemTra,
      loaiDichVu: loaiDichVu,
      soKhach: soKhach,
      canhBaoTrungLich: checkTrung.trungLich ? checkTrung.thongBao : '',
      daGuiEmailKhach: daGuiEmailKhach,
      thongBao:
        'Đã tiếp nhận đơn đặt xe ' + maDon + '! Điều phối sẽ liên hệ xác minh qua SĐT ' + sdt +
        ' trong thời gian sớm nhất. Bạn có thể dùng Mã đơn + SĐT này để tra cứu hoặc xác nhận đơn.'
    };
  } catch (err) {
    Logger.log('xuLyDatXe error: ' + err.message + '\n' + err.stack);
    return {
      ok: false,
      thongBao: 'Có lỗi hệ thống khi tạo đơn: ' + err.message
    };
  } finally {
    lock.releaseLock();
  }
}

// ==================== XÁC MINH & TRA CỨU ĐƠN HÀNG BẰNG SĐT ====================

/**
 * Tra cứu và xác minh đơn hàng bằng Số điện thoại (bắt buộc).
 * - Nếu nhập cả Mã đơn + SĐT: xác minh khớp chính xác SĐT mới trả chi tiết đầy đủ.
 * - Nếu chỉ nhập SĐT: trả tối đa 5 đơn gần nhất (đã che một phần thông tin) để khách chọn mã đơn cần xác minh.
 */
function traCuuDonBangSDT(maDonRaw, sdtRaw) {
  try {
    var sdt = chuanHoaSDT(sdtRaw);
    var maDon = String(maDonRaw || '').trim().toUpperCase();

    if (!sdt) {
      return {
        ok: false,
        thongBao: 'Vui lòng nhập Số điện thoại di động hợp lệ (10 chữ số, VD: 0912345678) để xác minh đơn hàng.'
      };
    }

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_DON_DAT_XE);
    if (!sheet || sheet.getLastRow() < 2) {
      return { ok: false, thongBao: 'Hệ thống chưa có dữ liệu đơn đặt xe nào.' };
    }

    var rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, HEADERS_DON_DAT_XE.length).getDisplayValues();

    // Trường hợp 1: Xác minh chính chủ bằng Mã đơn + SĐT
    if (maDon) {
      for (var i = rows.length - 1; i >= 0; i--) {
        var rowMaDon = String(rows[i][COL.MA_DON - 1] || '').trim().toUpperCase();
        if (rowMaDon === maDon) {
          var rowSdt = chuanHoaSDT(rows[i][COL.SDT - 1]);
          if (rowSdt !== sdt) {
            return {
              ok: false,
              thongBao: 'Số điện thoại không khớp với mã đơn ' + maDon + '. Vui lòng nhập đúng SĐT đã dùng khi đặt xe.'
            };
          }
          return {
            ok: true,
            mode: 'DETAIL',
            donHang: {
              maDon: rows[i][COL.MA_DON - 1],
              thoiGianDat: rows[i][COL.THOI_GIAN_DAT - 1],
              hoTen: rows[i][COL.HO_TEN - 1],
              sdt: rowSdt,
              ngayDon: rows[i][COL.NGAY_DON - 1],
              gioDon: rows[i][COL.GIO_DON - 1],
              diemDon: rows[i][COL.DIEM_DON - 1],
              diemTra: rows[i][COL.DIEM_TRA - 1],
              loaiDichVu: rows[i][COL.LOAI_DICH_VU - 1],
              soKhach: rows[i][COL.SO_KHACH - 1],
              ghiChu: rows[i][COL.GHI_CHU - 1],
              trangThai: rows[i][COL.TRANG_THAI - 1],
              taiXe: rows[i][COL.TAI_XE - 1] || 'Đang sắp xếp',
              giaCuoc: rows[i][COL.GIA_CUOC - 1] || 'Liên hệ báo giá',
              xacMinhSdt: rows[i][COL.XAC_MINH_SDT - 1] || 'Chờ xác minh SĐT',
              gheTreEm: rows[i][COL.GHE_TRE_EM - 1] || 'Không',
              canhBaoTrungLich: rows[i][COL.CANH_BAO_TRUNG_LICH - 1] || 'Không'
            }
          };
        }
      }
      return {
        ok: false,
        thongBao: 'Không tìm thấy mã đơn ' + maDon + '. Vui lòng kiểm tra lại mã đơn hoặc để trống ô Mã đơn để tìm theo SĐT.'
      };
    }

    // Trường hợp 2: Chỉ nhập SĐT -> trả danh sách tối đa 5 đơn gần nhất
    var matchedList = [];
    for (var j = rows.length - 1; j >= 0 && matchedList.length < 5; j--) {
      if (chuanHoaSDT(rows[j][COL.SDT - 1]) === sdt) {
        matchedList.push({
          maDon: rows[j][COL.MA_DON - 1],
          ngayDon: rows[j][COL.NGAY_DON - 1],
          gioDon: rows[j][COL.GIO_DON - 1],
          loaiDichVu: rows[j][COL.LOAI_DICH_VU - 1],
          trangThai: rows[j][COL.TRANG_THAI - 1],
          xacMinhSdt: rows[j][COL.XAC_MINH_SDT - 1] || 'Chờ xác minh SĐT',
          diemDonRutGon: rutGonDiaChi_(rows[j][COL.DIEM_DON - 1]),
          diemTraRutGon: rutGonDiaChi_(rows[j][COL.DIEM_TRA - 1])
        });
      }
    }

    if (matchedList.length === 0) {
      return {
        ok: false,
        thongBao: 'Không tìm thấy đơn đặt xe nào gắn với SĐT ' + sdt + '.'
      };
    }

    return {
      ok: true,
      mode: 'LIST',
      sdt: sdt,
      danhSach: matchedList,
      thongBao: 'Tìm thấy ' + matchedList.length + ' đơn gần nhất cho SĐT ' + sdt + '. Bấm vào một đơn để xem chi tiết & xác minh.'
    };
  } catch (err) {
    Logger.log('traCuuDonBangSDT error: ' + err.message);
    return { ok: false, thongBao: 'Lỗi khi tra cứu đơn hàng: ' + err.message };
  }
}

/**
 * Khách hàng xác nhận đơn chính chủ hoặc hủy đơn thông qua xác minh Mã đơn + Số điện thoại.
 * hanhDong: 'XAC_NHAN' | 'YEU_CAU_HUY'
 */
function khachXacNhanDonBangSDT(maDonRaw, sdtRaw, hanhDong) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    return { ok: false, thongBao: 'Hệ thống đang bận, vui lòng thử lại sau vài giây.' };
  }

  try {
    var maDon = String(maDonRaw || '').trim().toUpperCase();
    var sdt = chuanHoaSDT(sdtRaw);
    if (!maDon || !sdt) {
      return { ok: false, thongBao: 'Cần nhập đầy đủ Mã đơn và Số điện thoại hợp lệ để thực hiện.' };
    }

    var cfg = docCauHinh_();
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_DON_DAT_XE);
    if (!sheet || sheet.getLastRow() < 2) {
      return { ok: false, thongBao: 'Không tìm thấy dữ liệu đơn hàng.' };
    }

    var rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, HEADERS_DON_DAT_XE.length).getDisplayValues();
    var targetRowIndex = -1;
    var targetRowData = null;

    for (var i = rows.length - 1; i >= 0; i--) {
      if (String(rows[i][COL.MA_DON - 1] || '').trim().toUpperCase() === maDon) {
        if (chuanHoaSDT(rows[i][COL.SDT - 1]) !== sdt) {
          return { ok: false, thongBao: 'Xác minh thất bại: Số điện thoại không khớp với mã đơn ' + maDon + '.' };
        }
        targetRowIndex = i + 2;
        targetRowData = rows[i];
        break;
      }
    }

    if (targetRowIndex === -1) {
      return { ok: false, thongBao: 'Không tìm thấy mã đơn ' + maDon + '.' };
    }

    var trangThaiHienTai = String(targetRowData[COL.TRANG_THAI - 1] || '').trim();
    var nowStr = Utilities.formatDate(new Date(), cfg.MUI_GIO, 'dd/MM/yyyy HH:mm');
    var ghiChuCu = String(targetRowData[COL.GHI_CHU - 1] || '').trim();

    if (hanhDong === 'XAC_NHAN') {
      if (trangThaiHienTai === 'Hủy' || trangThaiHienTai === 'Hoàn thành') {
        return { ok: false, thongBao: 'Đơn hàng đang ở trạng thái "' + trangThaiHienTai + '", không thể xác minh thêm.' };
      }
      var xacMinhCu = String(targetRowData[COL.XAC_MINH_SDT - 1] || '').trim();
      var xacMinhMoi = xacMinhCu === 'Đã gọi/Zalo xác minh' ? xacMinhCu : 'Khách tự xác nhận SĐT';
      sheet.getRange(targetRowIndex, COL.XAC_MINH_SDT).setValue(xacMinhMoi);
      sheet.getRange(targetRowIndex, COL.GHI_CHU).setValue(
        (ghiChuCu ? ghiChuCu + ' | ' : '') + '[Khách xác minh SĐT lúc ' + nowStr + ']'
      );

      guiEmailCapNhatAdmin_(
        '[XÁC MINH SĐT] Khách đã xác nhận đơn ' + maDon,
        'Khách hàng ' + targetRowData[COL.HO_TEN - 1] + ' (SĐT: ' + sdt + ') vừa tự xác minh chính chủ đơn ' +
        maDon + ' (' + targetRowData[COL.NGAY_DON - 1] + ' ' + targetRowData[COL.GIO_DON - 1] + ') lúc ' + nowStr + '.',
        ss.getUrl(),
        cfg
      );

      return {
        ok: true,
        trangThai: trangThaiHienTai,
        xacMinhSdt: xacMinhMoi,
        thongBao: 'Đã xác minh đơn ' + maDon + ' bằng SĐT ' + sdt + ' thành công! Điều phối sẽ sớm chốt tài xế cho bạn.'
      };
    }

    if (hanhDong === 'YEU_CAU_HUY') {
      if (trangThaiHienTai === 'Đang chạy' || trangThaiHienTai === 'Hoàn thành') {
        return {
          ok: false,
          thongBao: 'Đơn đang ở trạng thái "' + trangThaiHienTai + '". Vui lòng gọi trực tiếp hotline ' + cfg.SDT_HOTLINE + '.'
        };
      }
      if (trangThaiHienTai === 'Hủy') {
        return { ok: true, trangThai: 'Hủy', thongBao: 'Đơn hàng ' + maDon + ' đã được hủy trước đó.' };
      }

      sheet.getRange(targetRowIndex, COL.TRANG_THAI).setValue('Hủy');
      sheet.getRange(targetRowIndex, COL.GHI_CHU).setValue(
        (ghiChuCu ? ghiChuCu + ' | ' : '') + '[Khách hủy qua xác minh SĐT lúc ' + nowStr + ']'
      );

      // Xóa sự kiện Calendar nếu có
      var evId = String(targetRowData[COL.CALENDAR_EVENT_ID - 1] || '').trim();
      if (evId) {
        xoaSuKienCalendar_(evId, cfg);
      }

      guiEmailCapNhatAdmin_(
        '[KHÁCH HỦY ĐƠN] ' + maDon + ' - ' + sdt,
        'Khách hàng ' + targetRowData[COL.HO_TEN - 1] + ' (SĐT: ' + sdt + ') đã hủy đơn ' + maDon +
        ' (' + targetRowData[COL.NGAY_DON - 1] + ' ' + targetRowData[COL.GIO_DON - 1] + ') qua xác minh SĐT lúc ' + nowStr +
        '. Sự kiện Google Calendar (nếu có) đã được gỡ bỏ tự động.',
        ss.getUrl(),
        cfg
      );

      return {
        ok: true,
        trangThai: 'Hủy',
        thongBao: 'Đã hủy đơn ' + maDon + ' thành công và giải phóng lịch chạy.'
      };
    }

    return { ok: false, thongBao: 'Hành động không được hỗ trợ.' };
  } catch (err) {
    Logger.log('khachXacNhanDonBangSDT error: ' + err.message);
    return { ok: false, thongBao: 'Lỗi khi cập nhật đơn hàng: ' + err.message };
  } finally {
    lock.releaseLock();
  }
}

// ==================== TRIGGER ĐỒNG BỘ GOOGLE SHEETS <-> CALENDAR ====================

/**
 * Cài đặt Installable Trigger cho hàm xuLyKhiSuaSheet (không tạo trùng).
 * Lưu ý: Dùng Installable Trigger thay vì simple onEdit vì cần quyền gọi CalendarApp & MailApp.
 */
function caiDatTriggerTuDong() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var triggers = ScriptApp.getProjectTriggers();
  var daTonTai = false;

  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'xuLyKhiSuaSheet') {
      daTonTai = true;
      break;
    }
  }

  if (!daTonTai) {
    ScriptApp.newTrigger('xuLyKhiSuaSheet')
      .forSpreadsheet(ss)
      .onEdit()
      .create();
  }

  try {
    SpreadsheetApp.getUi().alert(
      daTonTai
        ? 'Trigger tự động đồng bộ Sheet (xuLyKhiSuaSheet) đã được cài đặt từ trước.'
        : 'Đã cài đặt Trigger tự động đồng bộ Sheet (xuLyKhiSuaSheet) thành công!'
    );
  } catch (e) {
    Logger.log('caiDatTriggerTuDong completed. daTonTai=' + daTonTai);
  }
}

/**
 * Installable Trigger chạy khi Admin chỉnh sửa dữ liệu trong sheet Don_Dat_Xe:
 * - Đổi trạng thái -> Hủy: tự động xóa sự kiện Calendar.
 * - Đổi trạng thái -> Đã xác nhận: cập nhật tiêu đề/màu Calendar + gửi email xác nhận cho khách (nếu có email).
 * - Đổi trạng thái -> Hoàn thành hoặc sửa Giá cước/Chi phí: đảm bảo công thức Lợi nhuận chính xác.
 * - Đổi Ngày đón / Giờ đón: cập nhật lại thời gian sự kiện trên Calendar.
 */
function xuLyKhiSuaSheet(e) {
  try {
    if (!e || !e.range) return;
    var sheet = e.range.getSheet();
    if (sheet.getName() !== SHEET_DON_DAT_XE) return;

    var row = e.range.getRow();
    var col = e.range.getColumn();
    if (row < 2) return;

    // Chỉ xử lý khi sửa các cột liên quan đến lịch, trạng thái, tài xế hoặc doanh thu
    var watchedCols = [
      COL.NGAY_DON, COL.GIO_DON, COL.TRANG_THAI,
      COL.TAI_XE, COL.GIA_CUOC, COL.CHI_PHI
    ];
    if (watchedCols.indexOf(col) === -1) return;

    var cfg = docCauHinh_();
    var values = sheet.getRange(row, 1, 1, HEADERS_DON_DAT_XE.length).getDisplayValues()[0];
    var maDon = String(values[COL.MA_DON - 1] || '').trim();
    if (!maDon) return;

    var trangThai = String(values[COL.TRANG_THAI - 1] || '').trim();
    var eventId = String(values[COL.CALENDAR_EVENT_ID - 1] || '').trim();

    // Đảm bảo công thức Lợi nhuận luôn đúng
    if (col === COL.TRANG_THAI || col === COL.GIA_CUOC || col === COL.CHI_PHI) {
      sheet.getRange(row, COL.LOI_NHUAN).setFormula(taoCongThucLoiNhuan_(row, layDauPhanCachCongThuc_(sheet.getParent())));
    }

    // Đồng bộ Google Calendar theo thay đổi
    if (col === COL.TRANG_THAI && trangThai === 'Hủy') {
      if (eventId) {
        xoaSuKienCalendar_(eventId, cfg);
      }
      return;
    }

    if (col === COL.TRANG_THAI || col === COL.NGAY_DON || col === COL.GIO_DON || col === COL.TAI_XE) {
      capNhatSuKienCalendarTheoDong_(sheet, row, values, cfg);
    }

    // Nếu vừa chuyển sang "Đã xác nhận" và khách có Email -> gửi email xác nhận chính thức
    if (col === COL.TRANG_THAI && trangThai === 'Đã xác nhận') {
      var emailKhach = String(values[COL.EMAIL - 1] || '').trim();
      if (emailKhach) {
        guiEmailDaXacNhanChuyen_(values, cfg);
      }
    }
  } catch (err) {
    Logger.log('xuLyKhiSuaSheet error: ' + err.message);
  }
}

/**
 * Hỗ trợ tùy chọn Google Forms (nếu người dùng gắn Google Form vào bảng tính thay vì Web App).
 */
function xuLyKhiGuiGoogleForm(e) {
  try {
    if (!e || !e.namedValues) return;
    var nv = e.namedValues;
    var pick = function (keys) {
      for (var i = 0; i < keys.length; i++) {
        if (nv[keys[i]] && nv[keys[i]][0]) return String(nv[keys[i]][0]).trim();
      }
      return '';
    };

    var formData = {
      hoTen: pick(['Họ tên', 'Họ và tên', 'Ho_Ten']),
      sdt: pick(['Số điện thoại', 'SĐT', 'SDT']),
      email: pick(['Email', 'Địa chỉ email']),
      ngayDon: pick(['Ngày đón', 'Ngay_Don']),
      gioDon: pick(['Giờ đón', 'Gio_Don']),
      diemDon: pick(['Điểm đón', 'Diem_Don']),
      diemTra: pick(['Điểm trả', 'Diem_Tra']),
      loaiDichVu: pick(['Loại dịch vụ', 'Loại xe/Dịch vụ', 'Loai_Dich_Vu']) || 'Nội đô',
      soKhach: pick(['Số hành khách', 'Số khách', 'So_Khach']) || '1',
      coTreEmDuoi10: /có|yes|true/i.test(pick(['Có trẻ em dưới 10 tuổi/dưới 1,35m', 'Ghế trẻ em', 'Ghe_Tre_Em'])),
      dongYHopDongDienTu: true,
      ghiChu: pick(['Ghi chú', 'Yêu cầu đặc biệt', 'Ghi_Chu'])
    };

    var res = xuLyDatXe(formData);
    Logger.log('xuLyKhiGuiGoogleForm result: ' + JSON.stringify(res));
  } catch (err) {
    Logger.log('xuLyKhiGuiGoogleForm error: ' + err.message);
  }
}

// ==================== GOOGLE CALENDAR HELPERS ====================

function layCalendar_(cfg) {
  var calId = cfg.CALENDAR_ID || 'primary';
  if (calId === 'primary') {
    return CalendarApp.getDefaultCalendar();
  }
  return CalendarApp.getCalendarById(calId) || CalendarApp.getDefaultCalendar();
}

function taoSuKienCalendar_(info, cfg) {
  try {
    var calendar = layCalendar_(cfg);
    if (!calendar) {
      return { eventId: '', calendarUrl: '' };
    }

    var title = '[' + info.maDon + '] ' + info.hoTen + ' - ' + info.sdt + ' | ' + info.diemDon + ' → ' + info.diemTra;
    var descLines = [
      'Mã đơn: ' + info.maDon,
      'Khách hàng: ' + info.hoTen,
      'SĐT xác minh: ' + info.sdt,
      'Email: ' + (info.email || '(Không cung cấp)'),
      'Loại dịch vụ: ' + info.loaiDichVu,
      'Số hành khách: ' + info.soKhach + ' người (xe ' + cfg.SO_CHO_NGOI_XE + ' chỗ)',
      'Ghế an toàn trẻ em (<10t/<1,35m): ' + (info.coTreEmDuoi10 ? 'CÓ - Cần chuẩn bị' : 'Không'),
      'Điểm đón: ' + info.diemDon,
      'Điểm trả: ' + info.diemTra,
      'Cảnh báo trùng lịch: ' + info.canhBaoTrungLich,
      'Ghi chú: ' + (info.ghiChu || '(Không có)'),
      '---',
      'Quản lý đơn trên Google Sheets: ' + info.sheetUrl
    ];

    var event = calendar.createEvent(title, info.startTime, info.endTime, {
      location: info.diemDon,
      description: descLines.join('\n')
    });

    // Đánh dấu màu vàng khi mới tạo (Chờ xác nhận) hoặc đỏ nếu có cảnh báo trùng lịch
    try {
      if (info.canhBaoTrungLich && info.canhBaoTrungLich !== 'Không') {
        event.setColor(CalendarApp.EventColor.RED);
      } else {
        event.setColor(CalendarApp.EventColor.YELLOW);
      }
    } catch (colorErr) {
      // Một số loại lịch không hỗ trợ đổi màu thì bỏ qua
    }

    var dateParam = Utilities.formatDate(info.startTime, cfg.MUI_GIO, 'yyyy/MM/dd');
    return {
      eventId: event.getId(),
      calendarUrl: 'https://calendar.google.com/calendar/u/0/r/day/' + dateParam
    };
  } catch (err) {
    Logger.log('taoSuKienCalendar_ error: ' + err.message);
    return { eventId: '', calendarUrl: 'https://calendar.google.com/' };
  }
}

function capNhatSuKienCalendarTheoDong_(sheet, row, values, cfg) {
  try {
    var calendar = layCalendar_(cfg);
    if (!calendar) return;

    var maDon = values[COL.MA_DON - 1];
    var hoTen = values[COL.HO_TEN - 1];
    var sdt = values[COL.SDT - 1];
    var ngayDon = values[COL.NGAY_DON - 1];
    var gioDon = values[COL.GIO_DON - 1];
    var diemDon = values[COL.DIEM_DON - 1];
    var diemTra = values[COL.DIEM_TRA - 1];
    var loaiDichVu = values[COL.LOAI_DICH_VU - 1];
    var trangThai = values[COL.TRANG_THAI - 1];
    var taiXe = values[COL.TAI_XE - 1];
    var eventId = String(values[COL.CALENDAR_EVENT_ID - 1] || '').trim();

    var startTime = parseNgayGio_(ngayDon, gioDon);
    if (!startTime) return;
    var endTime = new Date(startTime.getTime() + layThoiLuongPhut_(loaiDichVu, cfg) * 60000);

    var prefix = trangThai === 'Đã xác nhận' ? '[ĐÃ XÁC NHẬN] ' : (trangThai === 'Hoàn thành' ? '[HOÀN THÀNH] ' : '');
    var driverSuffix = taiXe ? ' (TX: ' + taiXe + ')' : '';
    var newTitle = prefix + '[' + maDon + '] ' + hoTen + ' - ' + sdt + ' | ' + diemDon + ' → ' + diemTra + driverSuffix;

    var event = eventId ? calendar.getEventById(eventId) : null;
    if (event) {
      event.setTitle(newTitle);
      event.setTime(startTime, endTime);
      event.setLocation(diemDon);
      try {
        if (trangThai === 'Đã xác nhận') event.setColor(CalendarApp.EventColor.GREEN);
        else if (trangThai === 'Đang chạy') event.setColor(CalendarApp.EventColor.BLUE);
        else if (trangThai === 'Hoàn thành') event.setColor(CalendarApp.EventColor.GRAY);
      } catch (e) {}
    } else if (trangThai !== 'Hủy') {
      // Nếu chưa có sự kiện Calendar thì tạo mới và lưu ID lại
      var created = taoSuKienCalendar_({
        maDon: maDon,
        hoTen: hoTen,
        sdt: sdt,
        email: values[COL.EMAIL - 1],
        diemDon: diemDon,
        diemTra: diemTra,
        loaiDichVu: loaiDichVu,
        soKhach: values[COL.SO_KHACH - 1],
        coTreEmDuoi10: values[COL.GHE_TRE_EM - 1] === 'Có',
        ghiChu: values[COL.GHI_CHU - 1],
        canhBaoTrungLich: values[COL.CANH_BAO_TRUNG_LICH - 1] || 'Không',
        startTime: startTime,
        endTime: endTime,
        sheetUrl: SpreadsheetApp.getActiveSpreadsheet().getUrl()
      }, cfg);
      if (created.eventId) {
        sheet.getRange(row, COL.CALENDAR_EVENT_ID).setNumberFormat('@').setValue(created.eventId);
      }
    }
  } catch (err) {
    Logger.log('capNhatSuKienCalendarTheoDong_ error: ' + err.message);
  }
}

function xoaSuKienCalendar_(eventId, cfg) {
  try {
    var calendar = layCalendar_(cfg);
    if (!calendar || !eventId) return;
    var event = calendar.getEventById(eventId);
    if (event) {
      event.deleteEvent();
    }
  } catch (err) {
    Logger.log('xoaSuKienCalendar_ error: ' + err.message);
  }
}

// ==================== GMAIL THÔNG BÁO ====================

function guiEmailThongBaoAdmin_(info, cfg) {
  try {
    if (!cfg.EMAIL_ADMIN || cfg.EMAIL_ADMIN === 'youremail@gmail.com') {
      Logger.log('Bỏ qua gửi email Admin vì EMAIL_ADMIN chưa được cấu hình thật.');
      return false;
    }

    var conflictBadge = info.canhBaoTrungLich !== 'Không'
      ? '<p style="background:#fee2e2;color:#991b1b;padding:10px;border-radius:6px;font-weight:bold;">⚠️ ' + escapeHtml_(info.canhBaoTrungLich) + '</p>'
      : '';
    var childBadge = info.coTreEmDuoi10
      ? '<p style="background:#fef3c7;color:#92400e;padding:10px;border-radius:6px;font-weight:bold;">👶 Khách có trẻ em dưới 10 tuổi / dưới 1,35m — Cần chuẩn bị ghế an toàn trẻ em!</p>'
      : '';

    var subject = (info.canhBaoTrungLich !== 'Không' ? '[TRÙNG LỊCH] ' : '[ĐƠN MỚI] ') +
      info.maDon + ' | ' + info.hoTen + ' (' + info.sdt + ') - ' + info.ngayDon + ' ' + info.gioDon;

    var htmlBody =
      '<div style="font-family:Arial,sans-serif;max-width:600px;margin:0 auto;color:#1e293b;">' +
        '<h2 style="color:#0f766e;margin-bottom:8px;">🚗 Đơn đặt xe mới: ' + escapeHtml_(info.maDon) + '</h2>' +
        conflictBadge +
        childBadge +
        '<table style="width:100%;border-collapse:collapse;margin:12px 0;">' +
          rowHtml_('Khách hàng', info.hoTen) +
          rowHtml_('SĐT xác minh', '<strong>' + escapeHtml_(info.sdt) + '</strong>', true) +
          rowHtml_('Email khách', info.email || '(Không có)') +
          rowHtml_('Ngày & giờ đón', info.ngayDon + ' lúc ' + info.gioDon) +
          rowHtml_('Loại dịch vụ', info.loaiDichVu) +
          rowHtml_('Số hành khách', info.soKhach + ' khách (Xe ' + cfg.SO_CHO_NGOI_XE + ' chỗ)') +
          rowHtml_('Điểm đón', info.diemDon) +
          rowHtml_('Điểm trả', info.diemTra) +
          rowHtml_('Ghi chú', info.ghiChu || '(Không có)') +
        '</table>' +
        '<p style="margin:16px 0;"><strong>Bước tiếp theo:</strong> Gọi điện hoặc nhắn Zalo xác minh đơn hàng với khách, sau đó cập nhật cột <code>Xac_Minh_SDT</code> và <code>Trang_Thai</code> trên Google Sheets.</p>' +
        '<div style="margin:18px 0;">' +
          '<a href="tel:' + encodeURIComponent(info.sdt) + '" style="display:inline-block;background:#0f766e;color:#fff;padding:10px 14px;border-radius:6px;text-decoration:none;margin-right:8px;margin-bottom:8px;">📞 Gọi xác minh SĐT</a>' +
          '<a href="https://zalo.me/' + encodeURIComponent(info.sdt) + '" style="display:inline-block;background:#0284c7;color:#fff;padding:10px 14px;border-radius:6px;text-decoration:none;margin-right:8px;margin-bottom:8px;">💬 Nhắn Zalo khách</a>' +
          '<a href="' + escapeHtml_(info.calendarUrl) + '" style="display:inline-block;background:#475569;color:#fff;padding:10px 14px;border-radius:6px;text-decoration:none;margin-right:8px;margin-bottom:8px;">📅 Mở Google Calendar</a>' +
          '<a href="' + escapeHtml_(info.sheetUrl) + '" style="display:inline-block;background:#1e293b;color:#fff;padding:10px 14px;border-radius:6px;text-decoration:none;margin-bottom:8px;">📊 Mở Google Sheets</a>' +
        '</div>' +
      '</div>';

    MailApp.sendEmail({
      to: cfg.EMAIL_ADMIN,
      subject: subject,
      htmlBody: htmlBody
    });
    return true;
  } catch (err) {
    Logger.log('guiEmailThongBaoAdmin_ error: ' + err.message);
    return false;
  }
}

function guiEmailXacNhanKhach_(info, cfg) {
  try {
    if (!info.email) return false;
    var subject = '[' + cfg.TEN_DICH_VU + '] Đã tiếp nhận yêu cầu đặt xe ' + info.maDon;
    var htmlBody =
      '<div style="font-family:Arial,sans-serif;max-width:600px;margin:0 auto;color:#1e293b;">' +
        '<h2 style="color:#0f766e;">Cảm ơn bạn đã đặt xe tại ' + escapeHtml_(cfg.TEN_DICH_VU) + '</h2>' +
        '<p>Chúng tôi đã tiếp nhận yêu cầu đặt xe của bạn. Tài xế/điều phối sẽ liên hệ xác minh qua SĐT <strong>' + escapeHtml_(info.sdt) + '</strong> trong thời gian sớm nhất.</p>' +
        '<table style="width:100%;border-collapse:collapse;margin:12px 0;">' +
          rowHtml_('Mã đơn hàng', '<strong>' + escapeHtml_(info.maDon) + '</strong>', true) +
          rowHtml_('SĐT xác minh đơn', info.sdt) +
          rowHtml_('Thời gian đón', info.ngayDon + ' lúc ' + info.gioDon) +
          rowHtml_('Điểm đón', info.diemDon) +
          rowHtml_('Điểm trả', info.diemTra) +
          rowHtml_('Dịch vụ / Số khách', info.loaiDichVu + ' — ' + info.soKhach + ' hành khách') +
          rowHtml_('Ghi chú', info.ghiChu || '(Không có)') +
        '</table>' +
        '<p style="font-size:13px;color:#475569;background:#f8fafc;padding:10px;border-radius:6px;">' +
          '<strong>Lưu ý an toàn & hợp đồng điện tử:</strong> Xe ' + cfg.SO_CHO_NGOI_XE + ' chỗ chở tối đa ' + cfg.SO_KHACH_TOI_DA +
          ' hành khách (+ 1 tài xế = ' + cfg.SO_CHO_NGOI_XE + ' người, tính cả trẻ em). Thông tin đặt xe được lưu để đối soát và lập hợp đồng vận tải điện tử theo quy định khi cần.' +
        '</p>' +
        '<p>Cần hỗ trợ nhanh, vui lòng gọi/Zalo hotline: <strong>' + escapeHtml_(cfg.SDT_HOTLINE) + '</strong>.</p>' +
      '</div>';

    MailApp.sendEmail({
      to: info.email,
      subject: subject,
      htmlBody: htmlBody
    });
    return true;
  } catch (err) {
    Logger.log('guiEmailXacNhanKhach_ error: ' + err.message);
    return false;
  }
}

function guiEmailDaXacNhanChuyen_(values, cfg) {
  try {
    var email = String(values[COL.EMAIL - 1] || '').trim();
    if (!email) return;
    var maDon = values[COL.MA_DON - 1];
    var taiXe = values[COL.TAI_XE - 1] || 'Sẽ thông báo trước giờ đón';
    var giaCuoc = values[COL.GIA_CUOC - 1] ? values[COL.GIA_CUOC - 1] + ' VNĐ' : 'Theo thỏa thuận';

    var htmlBody =
      '<div style="font-family:Arial,sans-serif;max-width:600px;margin:0 auto;color:#1e293b;">' +
        '<h2 style="color:#15803d;">✅ Đơn đặt xe ' + escapeHtml_(maDon) + ' đã được xác nhận</h2>' +
        '<p>Chuyến đi của bạn vào lúc <strong>' + escapeHtml_(values[COL.GIO_DON - 1]) + ' ngày ' + escapeHtml_(values[COL.NGAY_DON - 1]) + '</strong> đã được xác nhận.</p>' +
        '<table style="width:100%;border-collapse:collapse;margin:12px 0;">' +
          rowHtml_('Điểm đón', values[COL.DIEM_DON - 1]) +
          rowHtml_('Điểm trả', values[COL.DIEM_TRA - 1]) +
          rowHtml_('Tài xế phụ trách', taiXe) +
          rowHtml_('Giá cước dự kiến', giaCuoc) +
          rowHtml_('Hotline hỗ trợ', cfg.SDT_HOTLINE) +
        '</table>' +
      '</div>';

    MailApp.sendEmail({
      to: email,
      subject: '[' + cfg.TEN_DICH_VU + '] Xác nhận chuyến xe ' + maDon,
      htmlBody: htmlBody
    });
  } catch (err) {
    Logger.log('guiEmailDaXacNhanChuyen_ error: ' + err.message);
  }
}

function guiEmailCapNhatAdmin_(subject, message, sheetUrl, cfg) {
  try {
    if (!cfg.EMAIL_ADMIN || cfg.EMAIL_ADMIN === 'youremail@gmail.com') return;
    MailApp.sendEmail({
      to: cfg.EMAIL_ADMIN,
      subject: subject,
      htmlBody: '<p>' + escapeHtml_(message) + '</p><p><a href="' + escapeHtml_(sheetUrl) + '">Mở Google Sheets quản lý đơn</a></p>'
    });
  } catch (err) {
    Logger.log('guiEmailCapNhatAdmin_ error: ' + err.message);
  }
}

// ==================== PHÂN LUỒNG TRA CỨU THÔNG MINH & LỊCH ADMIN ====================

/**
 * Kiểm tra SĐT đã chuẩn hóa có thuộc danh sách SDT_ADMIN hay không.
 */
function laSdtAdmin_(sdtChuan, cfg) {
  if (!sdtChuan) return false;
  var rawList = String(cfg.SDT_ADMIN || cfg.SDT_HOTLINE || '').split(/[,;\s]+/);
  for (var i = 0; i < rawList.length; i++) {
    var item = chuanHoaSDT(rawList[i]);
    if (item && item === sdtChuan) return true;
  }
  return false;
}

/**
 * Nhận diện ô nhập duy nhất (Mã đơn hoặc Số điện thoại):
 * - Nếu là SĐT Admin -> trả role='ADMIN' để giao diện yêu cầu nhập mật khẩu mở lịch.
 * - Nếu là SĐT khách -> trả thẳng danh sách đơn của khách để quản lý.
 * - Nếu là Mã đơn -> kiểm tra tồn tại và yêu cầu xác minh bằng SĐT đã đặt.
 */
function kiemTraDinhDanhTraCuu(giaTriNhap) {
  try {
    var input = String(giaTriNhap || '').trim();
    if (!input) {
      return { ok: false, thongBao: 'Vui lòng nhập Số điện thoại hoặc Mã đơn.' };
    }

    var cfg = docCauHinh_();
    var sdt = chuanHoaSDT(input);

    // 1. Người dùng nhập Số điện thoại
    if (sdt) {
      if (laSdtAdmin_(sdt, cfg)) {
        return {
          ok: true,
          role: 'ADMIN',
          sdt: sdt,
          thongBao: 'Đã nhận diện SĐT quản trị (' + sdt + '). Vui lòng nhập mật khẩu để mở lịch điều phối.'
        };
      }
      var resKhach = traCuuDonBangSDT('', sdt);
      resKhach.role = 'CUSTOMER';
      resKhach.sdt = sdt;
      return resKhach;
    }

    // 2. Người dùng nhập Mã đơn (VD: DX-20261231-001)
    var maDon = input.toUpperCase();
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_DON_DAT_XE);
    if (!sheet || sheet.getLastRow() < 2) {
      return { ok: false, thongBao: 'Chưa có đơn hàng nào trong hệ thống.' };
    }

    var codes = sheet.getRange(2, COL.MA_DON, sheet.getLastRow() - 1, 1).getDisplayValues();
    for (var i = codes.length - 1; i >= 0; i--) {
      if (String(codes[i][0] || '').trim().toUpperCase() === maDon) {
        return {
          ok: true,
          role: 'ORDER_NEED_PHONE',
          maDon: maDon,
          thongBao: 'Tìm thấy đơn ' + maDon + '. Vui lòng nhập Số điện thoại đã đặt để xác minh chính chủ.'
        };
      }
    }

    return {
      ok: false,
      thongBao: 'Không tìm thấy mã đơn "' + maDon + '" và cũng chưa đúng định dạng SĐT Việt Nam (10 số). Vui lòng kiểm tra lại.'
    };
  } catch (err) {
    Logger.log('kiemTraDinhDanhTraCuu error: ' + err.message);
    return { ok: false, thongBao: 'Lỗi khi kiểm tra thông tin: ' + err.message };
  }
}

/**
 * Xác thực SĐT Admin + Mật khẩu và trả toàn bộ lịch chạy + KPI trong tháng (thangNam: 'YYYY-MM').
 */
function layLichAdmin(sdtAdmin, matKhau, thangNam) {
  try {
    var cfg = docCauHinh_();
    var sdtChuan = chuanHoaSDT(sdtAdmin);
    var mkNhap = String(matKhau || '').trim();
    var mkHeThong = String(cfg.MAT_KHAU_ADMIN || '').trim();

    if (!laSdtAdmin_(sdtChuan, cfg) || !mkHeThong || mkNhap !== mkHeThong) {
      return {
        ok: false,
        authFailed: true,
        thongBao: 'SĐT quản trị hoặc Mật khẩu không đúng. Vui lòng kiểm tra ô SDT_ADMIN và MAT_KHAU_ADMIN trong tab Cau_Hinh.'
      };
    }

    var tz = cfg.MUI_GIO || 'Asia/Ho_Chi_Minh';
    var ym = /^\d{4}-\d{2}$/.test(String(thangNam || '').trim())
      ? String(thangNam).trim()
      : Utilities.formatDate(new Date(), tz, 'yyyy-MM');

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_DON_DAT_XE);

    var stats = {
      tongCuoc: 0,
      choXacNhan: 0,
      daXacNhan: 0,
      dangChay: 0,
      hoanThanh: 0,
      huy: 0,
      trungLich: 0,
      doanhThu: 0,
      chiPhi: 0,
      loiNhuan: 0
    };
    var danhSach = [];

    if (sheet && sheet.getLastRow() >= 2) {
      var rawValues = sheet.getRange(2, 1, sheet.getLastRow() - 1, HEADERS_DON_DAT_XE.length).getValues();
      var displayValues = sheet.getRange(2, 1, sheet.getLastRow() - 1, HEADERS_DON_DAT_XE.length).getDisplayValues();

      for (var i = 0; i < displayValues.length; i++) {
        var d = displayValues[i];
        var r = rawValues[i];
        var maDon = String(d[COL.MA_DON - 1] || '').trim();
        var ngayDon = String(d[COL.NGAY_DON - 1] || '').trim();
        if (!maDon || ngayDon.indexOf(ym) !== 0) continue;

        var trangThai = String(d[COL.TRANG_THAI - 1] || 'Chờ xác nhận').trim();
        var giaCuoc = Number(r[COL.GIA_CUOC - 1]) || 0;
        var chiPhi = Number(r[COL.CHI_PHI - 1]) || 0;
        var loiNhuan = trangThai === 'Hoàn thành' ? (giaCuoc - chiPhi) : 0;
        var canhBao = String(d[COL.CANH_BAO_TRUNG_LICH - 1] || 'Không').trim();
        var loaiDichVu = String(d[COL.LOAI_DICH_VU - 1] || 'Nội đô').trim();

        stats.tongCuoc++;
        if (trangThai === 'Chờ xác nhận') stats.choXacNhan++;
        else if (trangThai === 'Đã xác nhận') stats.daXacNhan++;
        else if (trangThai === 'Đang chạy') stats.dangChay++;
        else if (trangThai === 'Hoàn thành') {
          stats.hoanThanh++;
          stats.doanhThu += giaCuoc;
          stats.chiPhi += chiPhi;
          stats.loiNhuan += loiNhuan;
        } else if (trangThai === 'Hủy') stats.huy++;

        if (canhBao && canhBao !== 'Không') stats.trungLich++;

        danhSach.push({
          maDon: maDon,
          thoiGianDat: d[COL.THOI_GIAN_DAT - 1],
          hoTen: d[COL.HO_TEN - 1],
          sdt: chuanHoaSDT(d[COL.SDT - 1]) || d[COL.SDT - 1],
          email: d[COL.EMAIL - 1],
          ngayDon: ngayDon,
          gioDon: d[COL.GIO_DON - 1],
          thoiLuongPhut: layThoiLuongPhut_(loaiDichVu, cfg),
          diemDon: d[COL.DIEM_DON - 1],
          diemTra: d[COL.DIEM_TRA - 1],
          loaiDichVu: loaiDichVu,
          soKhach: Number(r[COL.SO_KHACH - 1]) || 1,
          ghiChu: d[COL.GHI_CHU - 1],
          trangThai: trangThai,
          taiXe: d[COL.TAI_XE - 1],
          giaCuoc: giaCuoc,
          chiPhi: chiPhi,
          loiNhuan: loiNhuan,
          xacMinhSdt: d[COL.XAC_MINH_SDT - 1] || 'Chờ xác minh SĐT',
          gheTreEm: d[COL.GHE_TRE_EM - 1] || 'Không',
          canhBaoTrungLich: canhBao
        });
      }
    }

    // Sắp xếp tăng dần theo Ngày đón + Giờ đón
    danhSach.sort(function (a, b) {
      var ka = a.ngayDon + ' ' + a.gioDon;
      var kb = b.ngayDon + ' ' + b.gioDon;
      return ka < kb ? -1 : ka > kb ? 1 : 0;
    });

    return {
      ok: true,
      thangNam: ym,
      sdtAdmin: sdtChuan,
      laPinMacDinh: mkHeThong === '123456',
      sheetUrl: ss.getUrl(),
      calendarUrl: 'https://calendar.google.com/',
      stats: stats,
      danhSach: danhSach
    };
  } catch (err) {
    Logger.log('layLichAdmin error: ' + err.message);
    return { ok: false, thongBao: 'Lỗi khi tải lịch Admin: ' + err.message };
  }
}

/**
 * Admin cập nhật nhanh trạng thái, xác minh SĐT, tài xế, giá cước, chi phí ngay từ giao diện lịch
 * và tự động đồng bộ Google Calendar + gửi email khách khi xác nhận.
 */
function adminCapNhatDon(sdtAdmin, matKhau, payload) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    return { ok: false, thongBao: 'Hệ thống đang bận, vui lòng thử lại sau vài giây.' };
  }

  try {
    var cfg = docCauHinh_();
    var sdtChuan = chuanHoaSDT(sdtAdmin);
    var mkHeThong = String(cfg.MAT_KHAU_ADMIN || '').trim();
    if (!laSdtAdmin_(sdtChuan, cfg) || !mkHeThong || String(matKhau || '').trim() !== mkHeThong) {
      return { ok: false, authFailed: true, thongBao: 'Phiên đăng nhập Admin không hợp lệ.' };
    }
    if (!payload || !payload.maDon) {
      return { ok: false, thongBao: 'Thiếu mã đơn cần cập nhật.' };
    }

    var maDon = String(payload.maDon).trim().toUpperCase();
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_DON_DAT_XE);
    if (!sheet || sheet.getLastRow() < 2) {
      return { ok: false, thongBao: 'Không tìm thấy bảng dữ liệu đơn hàng.' };
    }

    var rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, HEADERS_DON_DAT_XE.length).getDisplayValues();
    var targetRow = -1;
    var oldStatus = '';
    for (var i = rows.length - 1; i >= 0; i--) {
      if (String(rows[i][COL.MA_DON - 1] || '').trim().toUpperCase() === maDon) {
        targetRow = i + 2;
        oldStatus = String(rows[i][COL.TRANG_THAI - 1] || '').trim();
        break;
      }
    }
    if (targetRow === -1) {
      return { ok: false, thongBao: 'Không tìm thấy đơn ' + maDon + '.' };
    }

    var trangThai = TRANG_THAI_LIST.indexOf(payload.trangThai) !== -1 ? payload.trangThai : oldStatus;
    var xacMinhSdt = XAC_MINH_SDT_LIST.indexOf(payload.xacMinhSdt) !== -1
      ? payload.xacMinhSdt
      : rows[targetRow - 2][COL.XAC_MINH_SDT - 1];
    var taiXe = String(payload.taiXe !== undefined ? payload.taiXe : rows[targetRow - 2][COL.TAI_XE - 1]).trim();
    var giaCuoc = payload.giaCuoc === '' || payload.giaCuoc === null || payload.giaCuoc === undefined
      ? '' : (Number(payload.giaCuoc) || 0);
    var chiPhi = payload.chiPhi === '' || payload.chiPhi === null || payload.chiPhi === undefined
      ? '' : (Number(payload.chiPhi) || 0);

    sheet.getRange(targetRow, COL.TRANG_THAI).setValue(trangThai);
    sheet.getRange(targetRow, COL.TAI_XE).setValue(taiXe);
    sheet.getRange(targetRow, COL.GIA_CUOC).setValue(giaCuoc).setNumberFormat('#,##0');
    sheet.getRange(targetRow, COL.CHI_PHI).setValue(chiPhi).setNumberFormat('#,##0');
    sheet.getRange(targetRow, COL.LOI_NHUAN).setFormula(taoCongThucLoiNhuan_(targetRow, layDauPhanCachCongThuc_(ss)));
    sheet.getRange(targetRow, COL.XAC_MINH_SDT).setValue(xacMinhSdt);

    if (payload.ghiChu !== undefined) {
      sheet.getRange(targetRow, COL.GHI_CHU).setValue(String(payload.ghiChu || '').trim());
    }

    // Đồng bộ Google Calendar
    var updatedValues = sheet.getRange(targetRow, 1, 1, HEADERS_DON_DAT_XE.length).getDisplayValues()[0];
    if (trangThai === 'Hủy') {
      var evId = String(updatedValues[COL.CALENDAR_EVENT_ID - 1] || '').trim();
      if (evId) xoaSuKienCalendar_(evId, cfg);
    } else {
      capNhatSuKienCalendarTheoDong_(sheet, targetRow, updatedValues, cfg);
    }

    // Gửi email xác nhận cho khách nếu vừa chuyển sang "Đã xác nhận"
    if (trangThai === 'Đã xác nhận' && oldStatus !== 'Đã xác nhận') {
      var emailKhach = String(updatedValues[COL.EMAIL - 1] || '').trim();
      if (emailKhach) {
        guiEmailDaXacNhanChuyen_(updatedValues, cfg);
      }
    }

    return {
      ok: true,
      thongBao: 'Đã cập nhật đơn ' + maDon + ' (' + trangThai + ') và đồng bộ lịch!'
    };
  } catch (err) {
    Logger.log('adminCapNhatDon error: ' + err.message);
    return { ok: false, thongBao: 'Lỗi khi cập nhật đơn: ' + err.message };
  } finally {
    lock.releaseLock();
  }
}

// ==================== CÔNG CỤ DOANH THU & QUẢN TRỊ TRÊN SHEET ====================

/**
 * Tính thống kê doanh thu / chi phí / lợi nhuận theo tháng (VD: '2026-12') hoặc toàn thời gian (truyền rỗng).
 */
function tinhThongKeDoanhThu(thangNam) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_DON_DAT_XE);
  var result = {
    phamVi: thangNam || 'Toàn thời gian',
    tongCuoc: 0,
    hoanThanh: 0,
    huy: 0,
    doanhThu: 0,
    chiPhi: 0,
    loiNhuan: 0
  };
  if (!sheet || sheet.getLastRow() < 2) return result;

  var rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, HEADERS_DON_DAT_XE.length).getValues();
  for (var i = 0; i < rows.length; i++) {
    var maDon = String(rows[i][COL.MA_DON - 1] || '').trim();
    if (!maDon) continue;

    var ngayDon = String(rows[i][COL.NGAY_DON - 1] || '').trim();
    if (thangNam && ngayDon.indexOf(thangNam) !== 0) continue;

    var trangThai = String(rows[i][COL.TRANG_THAI - 1] || '').trim();
    result.tongCuoc++;

    if (trangThai === 'Hoàn thành') {
      var gia = Number(rows[i][COL.GIA_CUOC - 1]) || 0;
      var chi = Number(rows[i][COL.CHI_PHI - 1]) || 0;
      result.hoanThanh++;
      result.doanhThu += gia;
      result.chiPhi += chi;
      result.loiNhuan += (gia - chi);
    } else if (trangThai === 'Hủy') {
      result.huy++;
    }
  }
  return result;
}

/**
 * Menu helper: Hiển thị nhanh thống kê doanh thu tháng hiện tại.
 */
function hienThiThongKeNhanh() {
  var cfg = docCauHinh_();
  var ym = Utilities.formatDate(new Date(), cfg.MUI_GIO, 'yyyy-MM');
  var stats = tinhThongKeDoanhThu(ym);
  var msg =
    'THỐNG KÊ THÁNG ' + ym + '\n' +
    '- Tổng cuốc: ' + stats.tongCuoc + '\n' +
    '- Hoàn thành: ' + stats.hoanThanh + ' | Hủy: ' + stats.huy + '\n' +
    '- Doanh thu: ' + stats.doanhThu.toLocaleString('vi-VN') + ' VNĐ\n' +
    '- Chi phí: ' + stats.chiPhi.toLocaleString('vi-VN') + ' VNĐ\n' +
    '- Lợi nhuận ròng: ' + stats.loiNhuan.toLocaleString('vi-VN') + ' VNĐ';

  try {
    SpreadsheetApp.getUi().alert(msg);
  } catch (e) {
    Logger.log(msg);
  }
}

/**
 * Menu helper: Phục hồi công thức Lợi nhuận cho toàn bộ các dòng đơn hàng trong Don_Dat_Xe.
 */
function capNhatCongThucLoiNhuan() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_DON_DAT_XE);
  if (!sheet || sheet.getLastRow() < 2) return;

  var sep = layDauPhanCachCongThuc_(ss);
  var lastRow = sheet.getLastRow();
  var formulas = [];
  for (var r = 2; r <= lastRow; r++) {
    formulas.push([taoCongThucLoiNhuan_(r, sep)]);
  }
  sheet.getRange(2, COL.LOI_NHUAN, formulas.length, 1).setFormulas(formulas);
}

/**
 * Xác định dấu phân cách tham số trong công thức theo Locale của bảng tính Google Sheets:
 * - Locale Việt Nam (vi_VN) và các vùng dùng dấu phẩy thập phân -> dùng ';'
 * - Locale tiếng Anh / Mỹ (en_US, en_GB...) -> dùng ','
 */
function layDauPhanCachCongThuc_(ss) {
  var locale = String((ss && ss.getSpreadsheetLocale()) || 'en_US').toLowerCase();
  var commaLocales = ['en_', 'ja_', 'ko_', 'zh_', 'th_', 'ms_', 'hi_', 'he_', 'ar_'];
  for (var i = 0; i < commaLocales.length; i++) {
    if (locale.indexOf(commaLocales[i]) === 0) return ',';
  }
  return ';';
}

function taoCongThucLoiNhuan_(rowNum, sep) {
  return '=IF(M' + rowNum + '="Hoàn thành"' + sep + ' O' + rowNum + '-P' + rowNum + sep + ' 0)';
}

/**
 * Menu helper: Đồng bộ lại sự kiện Google Calendar cho dòng đang chọn trong Don_Dat_Xe.
 */
function dongBoLichDongDangChon() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getActiveSheet();
  if (sheet.getName() !== SHEET_DON_DAT_XE) {
    SpreadsheetApp.getUi().alert('Vui lòng chọn một dòng đơn hàng trong tab Don_Dat_Xe.');
    return;
  }
  var row = sheet.getActiveCell().getRow();
  if (row < 2) {
    SpreadsheetApp.getUi().alert('Vui lòng chọn từ dòng số 2 trở xuống.');
    return;
  }

  var cfg = docCauHinh_();
  var values = sheet.getRange(row, 1, 1, HEADERS_DON_DAT_XE.length).getDisplayValues()[0];
  if (!values[COL.MA_DON - 1]) return;

  if (values[COL.TRANG_THAI - 1] === 'Hủy') {
    xoaSuKienCalendar_(values[COL.CALENDAR_EVENT_ID - 1], cfg);
  } else {
    capNhatSuKienCalendarTheoDong_(sheet, row, values, cfg);
  }
  SpreadsheetApp.getUi().alert('Đã đồng bộ sự kiện Calendar cho đơn ' + values[COL.MA_DON - 1] + '.');
}

// ==================== TIỆN ÍCH NỘI BỘ ====================

function sinhMaDon_(sheet, dateObj, timeZone) {
  var dateKey = Utilities.formatDate(dateObj, timeZone, 'yyyyMMdd');
  var prefix = 'DX-' + dateKey + '-';
  var maxSeq = 0;

  if (sheet.getLastRow() >= 2) {
    var codes = sheet.getRange(2, COL.MA_DON, sheet.getLastRow() - 1, 1).getDisplayValues();
    for (var i = 0; i < codes.length; i++) {
      var code = String(codes[i][0] || '').trim();
      if (code.indexOf(prefix) === 0) {
        var seq = parseInt(code.slice(prefix.length), 10);
        if (!isNaN(seq) && seq > maxSeq) maxSeq = seq;
      }
    }
  }

  var nextSeq = String(maxSeq + 1);
  while (nextSeq.length < 3) nextSeq = '0' + nextSeq;
  return prefix + nextSeq;
}

function kiemTraDonTrungLap_(sheet, sdtChuan, startTime) {
  if (sheet.getLastRow() < 2) return null;
  var rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, HEADERS_DON_DAT_XE.length).getDisplayValues();
  for (var i = rows.length - 1; i >= 0; i--) {
    var trangThai = String(rows[i][COL.TRANG_THAI - 1] || '').trim();
    if (trangThai === 'Hủy' || trangThai === 'Hoàn thành') continue;
    if (chuanHoaSDT(rows[i][COL.SDT - 1]) !== sdtChuan) continue;

    var rowStart = parseNgayGio_(rows[i][COL.NGAY_DON - 1], rows[i][COL.GIO_DON - 1]);
    if (!rowStart) continue;

    var diffMin = Math.abs(rowStart.getTime() - startTime.getTime()) / 60000;
    if (diffMin <= 30) {
      return {
        maDon: rows[i][COL.MA_DON - 1],
        ngayDon: rows[i][COL.NGAY_DON - 1],
        gioDon: rows[i][COL.GIO_DON - 1]
      };
    }
  }
  return null;
}

function rutGonDiaChi_(text) {
  var s = String(text || '').trim();
  if (s.length <= 28) return s;
  return s.slice(0, 28) + '…';
}

function toPositiveInt_(value, fallback) {
  var n = parseInt(value, 10);
  return (!isNaN(n) && n > 0) ? n : fallback;
}

/**
 * Chuẩn hóa mã múi giờ IANA (tránh lỗi gõ Asia/Ha_noi bị rơi về GMT+0).
 */
function chuanHoaMuiGio_(tz) {
  var s = String(tz || '').trim();
  if (!s || /ha[_\s-]?noi|vietnam|gmt\s*\+?\s*0?7/i.test(s)) {
    return 'Asia/Ho_Chi_Minh';
  }
  return s;
}

function escapeHtml_(str) {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function rowHtml_(label, value, isRawHtml) {
  var val = isRawHtml ? value : escapeHtml_(value);
  return (
    '<tr>' +
      '<td style="padding:7px 10px;border:1px solid #e2e8f0;background:#f8fafc;width:36%;font-weight:bold;">' + escapeHtml_(label) + '</td>' +
      '<td style="padding:7px 10px;border:1px solid #e2e8f0;">' + val + '</td>' +
    '</tr>'
  );
}
