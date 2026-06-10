import * as XLSX from "xlsx";

export function readSampleExcel(): Buffer {
  const headers = [
    "STT",
    "Mã đặt chuyến",
    "Công ty",
    "Phòng ban",
    "Mã thẻ",
    "Tên trên thẻ",
    "Mã NV",
    "SĐT gán thẻ",
    "PTTT",
    "Tên khách hàng",
    "SĐT khách hàng",
    "Nguồn",
    "'Nhóm dịch vụ",
    "Dịch vụ (M)",
    "Điểm đón",
    "Điểm trả",
    "Quãng đường",
    "Bắt đầu (UTC+7)",
    "Kết thúc (UTC+7)",
    "Ghi chú",
    "Mã chuyến",
    "Mục đích chuyến",
    "Giá cước",
    "Phụ phí",
    "Tổng khuyến mại",
    "Mức chiết khấu",
    "Chiết khấu (Doanh nghiệp)",
    "Giá cước trước VAT",
    "VAT Giá cước",
    "Phụ phí trước VAT",
    "VAT Phụ phí",
    "Chiết khấu trước VAT",
    "VAT Chiết khấu",
    "Phí Nền tảng",
    "Tổng thanh toán",
    "",
    "Bảo hiểm",
    "Lý do lỗi",
    "BKS"
  ];
  const firstRow = [
    1,
    "01KPTX07XWSS60V2Y23BQC4521",
    "CÔNG TY TNHH HỆ THỐNG TRUYỀN TẢI VÀ PHÂN PHỐI TOSHIBA (VIỆT NAM)",
    "Kinh doanh thiết bị nhất thứ PRI",
    "1000010150362430",
    "Nguyễn Văn Thức",
    "22163A",
    "+84946583644",
    "VIRTUAL",
    "Nguyễn Văn Thức",
    "+84946583644",
    "CAR",
    "Xanh Car",
    "Green Car",
    "Gần Đường Lê Duẩn Phường Hòa Bình, Tỉnh Phú Thọ, Việt Nam",
    "(1) 83 Đà Giang Phường Hòa Bình, Tỉnh Phú Thọ, Việt Nam",
    1.33,
    "2026-04-22 22:30:08",
    "2026-04-22 22:36:46",
    "",
    "",
    "",
    23000,
    0,
    2000,
    0,
    0,
    19444.44444444444,
    1555.5555555555554,
    0,
    0,
    0,
    0,
    0,
    20999.999999999996,
    20999.999999999996,
    0,
    "",
    "19H10282"
  ];
  const rows = [headers, firstRow];

  for (let index = 2; index <= 381; index += 1) {
    rows.push([
      index,
      `BOOKING-${index}`,
      "TOSHIBA",
      "Dept",
      `CARD-${index}`,
      `Employee ${index}`,
      `EMP-${index}`,
      "",
      "VIRTUAL",
      `Employee ${index}`,
      "",
      "CAR",
      "Xanh Car",
      "Green Car",
      `Address From ${index}`,
      `Address To ${index}`,
      1,
      "2026-04-22 10:00:00",
      "",
      "",
      "",
      "",
      10000,
      0,
      0,
      0,
      0,
      10000,
      0,
      0,
      0,
      0,
      0,
      0,
      22000,
      22000,
      0,
      "",
      `BKS-${index}`
    ]);
  }

  const workbook = XLSX.utils.book_new();
  const worksheet = XLSX.utils.aoa_to_sheet(rows);
  XLSX.utils.book_append_sheet(workbook, worksheet, "Sheet1");
  return Buffer.from(XLSX.write(workbook, { type: "buffer", bookType: "xlsx" }));
}

export function toArrayBuffer(buffer: Buffer): ArrayBuffer {
  const copy = new Uint8Array(buffer.byteLength);
  copy.set(buffer);
  return copy.buffer;
}
