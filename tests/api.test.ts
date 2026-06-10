import { describe, expect, it } from "vitest";
import { POST } from "@/app/api/analyze-mapping/route";
import { readSampleExcel, toArrayBuffer } from "./test-utils";

describe("/api/analyze-mapping", () => {
  it("returns default mapping when OpenAI key is not provided in the request", async () => {
    const buffer = readSampleExcel();
    const formData = {
      get(name: string) {
        if (name === "taxiPartner") {
          return "XanhSM";
        }
        if (name === "sheetName") {
          return "Sheet1";
        }
        if (name === "file") {
          return {
            name: "Data Mẫu.xlsx",
            arrayBuffer: async () => toArrayBuffer(buffer)
          };
        }
        return null;
      }
    };

    const response = await POST({ formData: async () => formData } as unknown as Request);
    const json = await response.json();

    expect(response.status).toBe(200);
    expect(json.aiUsed).toBe(false);
    expect(json.sheetName).toBe("Sheet1");
    expect(json.headers).toContain("Mã đặt chuyến");
    expect(json.mapping["Taxi Code"].sourceColumn).toBe("Mã đặt chuyến");
    expect(json.mapping["Taxi Card/ Mã nhân viên/ Mã người đi"].sourceColumn).toBe("Mã NV");
  });
});
