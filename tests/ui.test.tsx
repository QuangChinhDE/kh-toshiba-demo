import { fireEvent, render, screen, waitFor } from "@testing-library/react";
import { afterEach, describe, expect, it, vi } from "vitest";
import Home from "@/app/page";
import { getSheetByName, parseWorkbookFromArrayBuffer } from "@/lib/excel";
import { buildDefaultMapping } from "@/lib/mapping";
import { readSampleExcel, toArrayBuffer } from "./test-utils";

afterEach(() => {
  vi.unstubAllGlobals();
});

describe("Home UI", () => {
  it("uploads Excel, receives mapping, remaps a column, and submits to Base", async () => {
    const buffer = readSampleExcel();
    const workbook = parseWorkbookFromArrayBuffer(toArrayBuffer(buffer), "Data Mẫu.xlsx");
    const sheet = getSheetByName(workbook, "Sheet1");

    vi.stubGlobal(
      "fetch",
      vi.fn(async (url, init) => {
        if (String(url).includes("/api/submit-ticket")) {
          return new Response(
            JSON.stringify({
              ok: true,
              ticketUrl: "https://service.base.vn/services/tickets/999",
              rowCount: sheet.rowCount,
              response: { data: { ticket_id: 999 } }
            }),
            {
              status: 200,
              headers: { "Content-Type": "application/json" }
            }
          );
        }

        const formData = init?.body as FormData;
        expect(formData.get("openAiApiKey")).toBe("openai-test-key");
        expect(formData.get("openAiModel")).toBe("gpt-3.5-turbo");

        return new Response(
          JSON.stringify({
            aiUsed: true,
            model: "test-model",
            fileName: "Data Mẫu.xlsx",
            sheetName: "Sheet1",
            headerRowIndex: sheet.headerRowIndex,
            headers: sheet.headers,
            standardColumns: [
              "Taxi Partner",
              "Taxi Code",
              "Taxi Card/ Mã nhân viên/ Mã người đi",
              "Taxi Name",
              "Employee name",
              "Trip date",
              "Prices",
              "Address From",
              "Address To"
            ],
            sampleRows: sheet.rows.slice(0, 15),
            rowCount: sheet.rowCount,
            mapping: buildDefaultMapping(sheet.headers, "XanhSM"),
            warnings: []
          }),
          {
            status: 200,
            headers: { "Content-Type": "application/json" }
          }
        );
      })
    );

    render(<Home />);

    fireEvent.change(screen.getByLabelText("OpenAI API key"), {
      target: { value: "openai-test-key" }
    });
    fireEvent.change(screen.getByLabelText("Taxi Partner"), {
      target: { value: "XanhSM" }
    });
    fireEvent.change(screen.getByLabelText("Ticket name"), {
      target: { value: "Taxi April" }
    });
    fireEvent.change(screen.getByLabelText("Username"), {
      target: { value: "toshiba.user" }
    });

    fireEvent.change(screen.getByLabelText("Excel file"), {
      target: {
        files: [
          new File([new Uint8Array(buffer)], "Data Mẫu.xlsx", {
            type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
          })
        ]
      }
    });

    await screen.findByText("Data Mẫu.xlsx");
    fireEvent.click(screen.getByRole("button", { name: /AI Mapping/i }));

    await screen.findByText("AI mapping completed.");
    const taxiCodeSelect = screen.getByLabelText("Taxi Code source") as HTMLSelectElement;
    expect(taxiCodeSelect.value).toBe("Mã đặt chuyến");

    fireEvent.change(taxiCodeSelect, { target: { value: "Mã chuyến" } });
    expect(taxiCodeSelect.value).toBe("Mã chuyến");

    fireEvent.click(screen.getByRole("button", { name: /Next: Preview/i }));
    fireEvent.click(screen.getByRole("button", { name: /^Submit$/i }));

    await screen.findByText("Submit result");
    await waitFor(() => {
      expect(screen.getByText("https://service.base.vn/services/tickets/999")).toBeInTheDocument();
    });
  });
});
