import { afterEach, describe, expect, it, vi } from "vitest";
import { POST } from "@/app/api/submit-ticket/route";
import { getSheetByName, parseWorkbookFromArrayBuffer } from "@/lib/excel";
import { buildDefaultMapping, transformRows } from "@/lib/mapping";
import { readSampleExcel, toArrayBuffer } from "./test-utils";

const envSnapshot = { ...process.env };

afterEach(() => {
  vi.useRealTimers();
  process.env = { ...envSnapshot };
  vi.unstubAllGlobals();
});

describe("/api/submit-ticket", () => {
  it("creates a Base ticket, uploads mapped Excel, and returns the ticket link", async () => {
    vi.useFakeTimers();
    process.env.url_api = "https://service.base.com.vn/extapi/v1/ticket/create";
    process.env.access_token_v2 = "test-token";
    process.env.service_id = "16143";
    process.env.block_id = "16144";
    process.env.ticket_link_base = "https://service.base.vn/services/tickets";

    const workbook = parseWorkbookFromArrayBuffer(toArrayBuffer(readSampleExcel()), "Data Mẫu.xlsx");
    const sheet = getSheetByName(workbook, "Sheet1");
    const mapping = buildDefaultMapping(sheet.headers, "XanhSM");
    const rows = transformRows(sheet.rows, mapping).rows.slice(0, 1);
    let fetchCount = 0;

    vi.stubGlobal(
      "fetch",
      vi.fn(async (url, init) => {
        fetchCount += 1;

        if (fetchCount === 1) {
          const params = new URLSearchParams(String(init?.body));

          expect(String(url)).toBe("https://service.base.com.vn/extapi/v1/ticket/create");
          expect(params.get("access_token_v2")).toBe("test-token");
          expect(params.get("service_id")).toBe("16143");
          expect(params.get("block_id")).toBe("16144");
          expect(params.get("name")).toBe("Taxi April");
          expect(params.get("username")).toBe("toshiba.user");
          expect(params.has("service_bang_thong_ke")).toBe(false);

          return new Response(JSON.stringify({ data: { root_id: 999, ticket_id: 123 } }), {
            status: 200,
            headers: { "Content-Type": "application/json" }
          });
        }

        expect(String(url)).toBe("https://service.base.com.vn/extapi/v1/ticket/edit.custom.fields");
        expect(init?.headers).toBeUndefined();

        const formData = init?.body as FormData;
        const uploadedFile = formData.get("service_file[]") as File;
        expect(formData.get("access_token_v2")).toBe("test-token");
        expect(formData.has("access_token")).toBe(false);
        expect(formData.get("service_id")).toBe("16143");
        expect(formData.get("ticket_id")).toBe("999");
        expect(formData.get("username")).toBe("toshiba.user");
        expect(formData.get("custom_field_ids")).toBe("service_file");
        expect(uploadedFile.name).toMatch(/^XanhSM-\d{8}-\d{6}\.xlsx$/);
        expect(uploadedFile.type).toBe(
          "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        );

        const uploadedWorkbook = parseWorkbookFromArrayBuffer(
          await uploadedFile.arrayBuffer(),
          uploadedFile.name
        );
        const uploadedSheet = getSheetByName(uploadedWorkbook, "Statistical Table");
        expect(uploadedSheet.headers).toEqual([
          "Taxi Partner",
          "Taxi Code",
          "Taxi Card/ Mã nhân viên/ Mã người đi",
          "Taxi Name",
          "Employee name",
          "Trip date",
          "Prices",
          "Address From",
          "Address To"
        ]);
        expect(uploadedSheet.rows[0]["Taxi Partner"]).toBe("XanhSM");
        expect(uploadedSheet.rows[0]["Taxi Code"]).toBe("01KPTX07XWSS60V2Y23BQC4521");

        return new Response(JSON.stringify({ ok: true }), {
          status: 200,
          headers: { "Content-Type": "application/json" }
        });
      })
    );

    const responsePromise = POST(
      new Request("http://localhost/api/submit-ticket", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          name: "Taxi April",
          username: "toshiba.user",
          taxiPartner: "XanhSM",
          rows
        })
      })
    );
    await vi.advanceTimersByTimeAsync(2000);
    const response = await responsePromise;
    const json = await response.json();

    expect(response.status).toBe(200);
    expect(json.ticketUrl).toBe("https://service.base.vn/services/tickets/999");
    expect(json.rootId).toBe("999");
    expect(fetchCount).toBe(2);
    expect(json.debug.request.create.body.access_token_v2).toBe("test...oken");
    expect(json.debug.request.edit.fields.custom_field_ids).toBe("service_file");
    expect(json.debug.request.edit.fields["service_file[]"].fileName).toMatch(
      /^XanhSM-\d{8}-\d{6}\.xlsx$/
    );
    expect(json.debug.request.edit.fields["service_file[]"].sizeBytes).toBeGreaterThan(0);
    expect(json.debug.response.create.status).toBe(200);
    expect(json.debug.response.edit.status).toBe(200);
  });
});
