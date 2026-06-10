import { describe, expect, it } from "vitest";
import { getSheetByName, parseWorkbookFromArrayBuffer } from "@/lib/excel";
import { buildDefaultMapping, createSubmitPayload, transformRows } from "@/lib/mapping";
import { readSampleExcel, toArrayBuffer } from "./test-utils";

describe("Mapping transform", () => {
  it("maps and formats the first sample trip row", () => {
    const workbook = parseWorkbookFromArrayBuffer(toArrayBuffer(readSampleExcel()), "Data Mẫu.xlsx");
    const sheet = getSheetByName(workbook, "Sheet1");
    const mapping = buildDefaultMapping(sheet.headers, "XanhSM");
    const result = transformRows(sheet.rows, mapping);
    const firstRow = result.rows[0];

    expect(result.rows.length).toBeGreaterThanOrEqual(380);
    expect(result.skippedCount).toBe(sheet.rowCount - result.rows.length);
    expect(firstRow["Taxi Partner"]).toBe("XanhSM");
    expect(firstRow["Taxi Code"]).toBe("01KPTX07XWSS60V2Y23BQC4521");
    expect(firstRow["Taxi Card/ Mã nhân viên/ Mã người đi"]).toBe("22163A");
    expect(firstRow["Taxi Name"]).toBe("Xanh SM");
    expect(firstRow["Employee name"]).toBe("Nguyễn Văn Thức");
    expect(firstRow["Trip date"]).toBe("22/04/2026");
    expect(firstRow["Prices"]).toBe(21000);
    expect(firstRow["Address From"]).toContain("Đường Lê Duẩn");
    expect(firstRow["Address To"]).toContain("83 Đà Giang");
  });

  it("creates the submit payload without persisting data", () => {
    const workbook = parseWorkbookFromArrayBuffer(toArrayBuffer(readSampleExcel()), "Data Mẫu.xlsx");
    const sheet = getSheetByName(workbook, "Sheet1");
    const mapping = buildDefaultMapping(sheet.headers, "XanhSM");
    const result = transformRows(sheet.rows, mapping);
    const payload = createSubmitPayload("XanhSM", "Data Mẫu.xlsx", mapping, result.rows);

    expect(payload.fileName).toBe("Data Mẫu.xlsx");
    expect(payload.taxiPartner).toBe("XanhSM");
    expect(payload.rowCount).toBe(result.rows.length);
    expect(payload.rows[0]["Taxi Code"]).toBe("01KPTX07XWSS60V2Y23BQC4521");
  });
});
