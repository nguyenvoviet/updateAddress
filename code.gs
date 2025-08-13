// =================================================================
// PHẦN 1: CẤU HÌNH TRUNG TÂM
// =================================================================

const SHEET_KHACHHANG = "KhachHang";
const SHEET_SAPNHAP = "SapNhap";

// **ĐỊNH NGHĨA VỊ TRÍ CÁC CỘT (0-based index)**
// Khi thay đổi vị trí cột trong sheet, bạn chỉ cần sửa các con số ở đây.
const COLS = {
  SO_DIEN_THOAI: 0,      // Cột A
  TEN_KHACH_HANG: 1,     // Cột B
  TOKEN: 4,              // Cột E
  LINK_GUI_KHACH: 5,     // Cột F
  DIACHI_LH_SONHA: 6,    // Cột G
  DIACHI_LH_TINH: 7,     // Cột H
  DIACHI_LH_PHUONGXA: 8, // Cột I
  DIACHI_TT_SONHA: 9,    // Cột J
  DIACHI_TT_TINH: 10,     // Cột K
  DIACHI_TT_PHUONGXA: 11, // Cột L
  THONG_TIN_KHAC: 12,    // Cột M
  DIA_CHI_GIONG_NHAU: 13,// Cột N
  TRANG_THAI: 14,        // Cột O
  THOI_GIAN_CAP_NHAT: 15,  // Cột P
  // thêm biến Địa chỉ liên hệ & Địa chỉ thường trú cũ
  DIACHI_LH_CU: 2,     // Cột C
  DIACHI_TT_CU: 3     // Cột D
};


// =================================================================
// PHẦN 2: MENU VÀ HÀM CHỨC NĂNG CHÍNH
// =================================================================

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Công cụ Tự Động')
    .addItem('Tạo Link Cập nhật cho Khách hàng', 'generateAllLinks')
    .addToUi();
}

function generateAllLinks() {
  const ui = SpreadsheetApp.getUi();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_KHACHHANG);
  if (!sheet) {
    ui.alert('Lỗi: Không tìm thấy trang tính "' + SHEET_KHACHHANG + '".');
    return;
  }
  
  const range = sheet.getDataRange();
  const values = range.getValues();
  //const webAppUrl = ScriptApp.getService().getUrl();
  const webAppUrl = "https://script.google.com/macros/s/AKfycbwdwZAzbOH9HZUaBLc6-gjpVMVAtDQPxVutrRLI8eXzzL_4CB6sX68yc6rzcYVRklAj/exec"

  if (!webAppUrl) {
     ui.alert('Lỗi: Bạn cần triển khai (Deploy) ứng dụng web trước.');
     return;
  }

  for (let i = 1; i < values.length; i++) {
    const soDienThoai = values[i][COLS.SO_DIEN_THOAI];
    
    if (soDienThoai && !values[i][COLS.TOKEN]) {
      const token = HASH_NGAN(soDienThoai);
      const link = webAppUrl + "?token=" + token;
      
      // Sử dụng COLS.TOKEN + 1 vì getRange là 1-based
      sheet.getRange(i + 1, COLS.TOKEN + 1).setValue(token);
      sheet.getRange(i + 1, COLS.LINK_GUI_KHACH + 1).setValue(link);
    }
  }
  ui.alert('Hoàn tất!');
}


// =================================================================
// PHẦN 3: LOGIC WEB APP
// =================================================================

function doGet(e) {
  const token = e.parameter.token;
  if (!token) {
    return HtmlService.createHtmlOutput('<h1>Lỗi: Đường dẫn không hợp lệ.</h1>');
  }

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_KHACHHANG);
  const data = sheet.getDataRange().getValues();
  let customerInfo = null;

  for (let i = 1; i < data.length; i++) {
    if (data[i][COLS.TOKEN] === token) {
      customerInfo = {
        name: data[i][COLS.TEN_KHACH_HANG],
        phone: data[i][COLS.SO_DIEN_THOAI],
        status: data[i][COLS.TRANG_THAI],
        // thêm biến Địa chỉ liên hệ & Địa chỉ thường trú cũ
        oldContact: data[i][COLS.DIACHI_LH_CU],
        oldPermanent: data[i][COLS.DIACHI_TT_CU]
      };
      break;
    }
  }

  if (!customerInfo) {
    return HtmlService.createHtmlOutput('<h1>Lỗi: Mã xác thực không tồn tại.</h1>');
  }

  if (customerInfo.status === "Đã cập nhật") {
    return HtmlService.createHtmlOutput('<h2>Thông báo</h2><p>Bạn đã cập nhật thông tin thành công trước đó. Cảm ơn bạn!</p>');
  }

  let htmlTemplate = HtmlService.createTemplateFromFile('index');
  htmlTemplate.tinhThanhList = getTinhThanh();
  htmlTemplate.token = token;
  htmlTemplate.name = customerInfo.name || '';
  htmlTemplate.phone = customerInfo.phone || '';

  // thêm biến Địa chỉ liên hệ & Địa chỉ thường trú cũ
  htmlTemplate.oldContact = customerInfo.oldContact || '';
  htmlTemplate.oldPermanent = customerInfo.oldPermanent || '';
  
  return htmlTemplate.evaluate().setTitle("Cập nhật Thông tin Khách hàng");
}

function processForm(formObject) {
    const token = formObject.token;
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_KHACHHANG);
    const data = sheet.getDataRange().getValues();
    let rowToUpdate = -1;
    for (let i = 1; i < data.length; i++) {
      if (data[i][COLS.TOKEN] === token) {
        rowToUpdate = i + 1;
        break;
      }
    }

    if (rowToUpdate === -1) {
      return "Lỗi: Không tìm thấy thông tin khách hàng.";
    }
    
    const diaChiKhacNhau = formObject.diaChiKhacNhau === "Có" ? "Có" : "Không";

    // getRange sử dụng index bắt đầu từ 1, nên ta cộng 1 vào giá trị của COLS
    sheet.getRange(rowToUpdate, COLS.DIACHI_LH_SONHA + 1).setValue(formObject.diaChiLH_SoNhaDuong);
    sheet.getRange(rowToUpdate, COLS.DIACHI_LH_TINH + 1).setValue(formObject.diaChiLH_TinhThanh);
    sheet.getRange(rowToUpdate, COLS.DIACHI_LH_PHUONGXA + 1).setValue(formObject.diaChiLH_PhuongXa);
    sheet.getRange(rowToUpdate, COLS.DIACHI_TT_SONHA + 1).setValue(formObject.diaChiTT_SoNhaDuong || "");
    sheet.getRange(rowToUpdate, COLS.DIACHI_TT_TINH + 1).setValue(formObject.diaChiTT_TinhThanh || "");
    sheet.getRange(rowToUpdate, COLS.DIACHI_TT_PHUONGXA + 1).setValue(formObject.diaChiTT_PhuongXa || "");
    sheet.getRange(rowToUpdate, COLS.THONG_TIN_KHAC + 1).setValue(formObject.thongTinKhac);
    sheet.getRange(rowToUpdate, COLS.DIA_CHI_GIONG_NHAU + 1).setValue(diaChiKhacNhau);
    sheet.getRange(rowToUpdate, COLS.TRANG_THAI + 1).setValue("Đã cập nhật");
    sheet.getRange(rowToUpdate, COLS.THOI_GIAN_CAP_NHAT + 1).setValue(new Date());

    return "Cảm ơn bạn đã cập nhật thông tin thành công!";
}

// ----- Các hàm lấy dữ liệu cho dropdown -----
function getTinhThanh() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_SAPNHAP);
  const data = sheet.getRange("A2:A" + sheet.getLastRow()).getValues();
  return [...new Set(data.flat())].filter(item => item);
}

function getPhuongXa(tinhThanh) {
  if (!tinhThanh) return [];
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_SAPNHAP);
  const data = sheet.getDataRange().getValues();
  const phuongXaList = [];
  for (let i = 1; i < data.length; i++) {
    if (data[i][0].trim() === tinhThanh.trim()) {
      phuongXaList.push(data[i][1].trim());
    }
  }
  return phuongXaList;
}

// =================================================================
// PHẦN 4: HÀM PHỤ TRỢ (Tạo Token)
// =================================================================
function HASH_NGAN(input) {
  const SECRET_KEY = "12345";
  if (!input) return null;
  const numericValue = parseInt(input.slice(-9) + SECRET_KEY, 10);
  return numericValue.toString(36);
}

//////////////////////////////////////////////////////

function getAllDiaChiFromSheet() {
  const sheet = SpreadsheetApp.getActive().getSheetByName("SapNhap");
  const data = sheet.getDataRange().getValues();
  const result = {};
  
  // Giả sử cột A: Tỉnh/Thành, cột B: Phường/Xã
  for (let i = 1; i < data.length; i++) { // Bỏ qua header
    const tinhThanh = data[i][0];
    const phuongXa = data[i][1];
    
    if (tinhThanh && phuongXa) {
      if (!result[tinhThanh]) {
        result[tinhThanh] = [];
      }
      if (!result[tinhThanh].includes(phuongXa)) {
        result[tinhThanh].push(phuongXa);
      }
    }
  }
  
  return result;
}

function getPhuongXa(tinhThanh) {
  const sheet = SpreadsheetApp.getActive().getSheetByName("SapNhap");
  const data = sheet.getDataRange().getValues();
  const phuongXaList = [];
  
  // Lọc phường/xã theo tỉnh thành
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === tinhThanh && data[i][1]) {
      phuongXaList.push(data[i][1]);
    }
  }
  
  return phuongXaList;
}
