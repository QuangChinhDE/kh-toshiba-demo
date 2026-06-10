import { STANDARD_COLUMNS, type StandardColumn, type StandardRow } from "./domain";

export const STANDARD_EXPORT_SHEET_NAME = "Statistical Table";
export const STANDARD_EXPORT_MIME_TYPE =
  "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

export function buildStandardExportTable(rows: StandardRow[]): Array<Array<string | number>> {
  return [
    [...STANDARD_COLUMNS],
    ...rows.map((row) => STANDARD_COLUMNS.map((column) => normalizeExportValue(row[column])))
  ];
}

export function buildExportFileName(taxiPartner: string, date = new Date()): string {
  const partnerName = taxiPartner.trim() || "Taxi-Partner";
  const safeName = partnerName.replace(/[\\/:*?"<>|]+/g, "-");
  return `${safeName}-${formatExportTimestamp(date)}.xlsx`;
}

function normalizeExportValue(value: StandardRow[StandardColumn]): string | number {
  if (value === undefined || value === null) {
    return "";
  }

  return value;
}

function formatExportTimestamp(date: Date): string {
  const year = date.getFullYear();
  const month = padDatePart(date.getMonth() + 1);
  const day = padDatePart(date.getDate());
  const hour = padDatePart(date.getHours());
  const minute = padDatePart(date.getMinutes());
  const second = padDatePart(date.getSeconds());

  return `${year}${month}${day}-${hour}${minute}${second}`;
}

function padDatePart(value: number): string {
  return String(value).padStart(2, "0");
}
