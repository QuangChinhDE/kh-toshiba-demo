import { describe, expect, it } from "vitest";
import { getSheetByName, parseWorkbookFromArrayBuffer } from "@/lib/excel";
import { readSampleExcel, toArrayBuffer } from "./test-utils";

describe("Excel parser", () => {
  it("reads the sample workbook and detects the real header row", () => {
    const workbook = parseWorkbookFromArrayBuffer(toArrayBuffer(readSampleExcel()), "Data Mẫu.xlsx");
    const sheet = getSheetByName(workbook, "Sheet1");

    expect(workbook.sheets).toHaveLength(1);
    expect(sheet.name).toBe("Sheet1");
    expect(sheet.headerRowIndex).toBe(0);
    expect(sheet.headers).toHaveLength(39);
    expect(sheet.headers.slice(0, 7)).toEqual([
      "STT",
      "Mã đặt chuyến",
      "Công ty",
      "Phòng ban",
      "Mã thẻ",
      "Tên trên thẻ",
      "Mã NV"
    ]);
    expect(sheet.rowCount).toBeGreaterThanOrEqual(380);
  });
});
