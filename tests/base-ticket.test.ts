import { describe, expect, it } from "vitest";
import { encodeRowsForBase, extractTicketUrl } from "@/lib/base-ticket";
import { getSheetByName, parseWorkbookFromArrayBuffer } from "@/lib/excel";
import { buildDefaultMapping, transformRows } from "@/lib/mapping";
import { readSampleExcel, toArrayBuffer } from "./test-utils";

describe("Base ticket helpers", () => {
  it("encodes the mapped output rows as a base64 JSON table without headers", () => {
    const workbook = parseWorkbookFromArrayBuffer(toArrayBuffer(readSampleExcel()), "Data Mẫu.xlsx");
    const sheet = getSheetByName(workbook, "Sheet1");
    const mapping = buildDefaultMapping(sheet.headers, "XanhSM");
    const firstRow = transformRows(sheet.rows, mapping).rows[0];
    const encoded = encodeRowsForBase([firstRow]);
    const decodedJson = Buffer.from(encoded, "base64").toString("utf8");
    const decoded = JSON.parse(decodedJson);

    expect(decodedJson).toContain("Nguy\\u1ec5n V\\u0103n Th\\u1ee9c");
    expect(decodedJson).toContain("22\\/04\\/2026");
    expect(decoded).toEqual([
      [
        "XanhSM",
        "01KPTX07XWSS60V2Y23BQC4521",
        "22163A",
        "Xanh SM",
        "Nguyễn Văn Thức",
        "22/04/2026",
        "21000",
        expect.stringContaining("Đường Lê Duẩn"),
        expect.stringContaining("83 Đà Giang")
      ]
    ]);
  });

  it("extracts a ticket URL or builds one from a ticket id", () => {
    expect(
      extractTicketUrl({
        data: {
          url: "https://service.base.vn/services/tickets/abc123"
        }
      })
    ).toBe("https://service.base.vn/services/tickets/abc123");

    expect(extractTicketUrl({ data: { ticket_id: 5678 } })).toBe(
      "https://service.base.vn/services/tickets/5678"
    );

    expect(extractTicketUrl({ data: { root_id: 36094, ticket_id: 5678 } })).toBe(
      "https://service.base.vn/services/tickets/36094"
    );
  });
});
