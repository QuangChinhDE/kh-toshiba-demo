import * as XLSX from "xlsx";
import {
  STANDARD_COLUMNS,
  type CellValue,
  type MappingConfig,
  type MappingEntry,
  type RawRow,
  type StandardColumn,
  type StandardRow,
  type SubmitPayload,
  type TransformResult
} from "./domain";

const TAXI_CARD_COLUMN = "Taxi Card/ Mã nhân viên/ Mã người đi";

export function normalizeKey(value: string): string {
  return value
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, "");
}

export function buildDefaultMapping(headers: string[], taxiPartner: string): MappingConfig {
  const taxiCodeColumn = findHeader(headers, ["Mã đặt chuyến", "Transaction ID", "Taxi Code", "Mã giao dịch"]);
  const taxiCardColumn =
    findHeader(headers, ["Mã NV", "Mã nhân viên", "Mã người đi"]) ??
    findHeader(headers, ["Mã thẻ", "Taxi Card"]);
  const employeeNameColumn = findHeader(headers, ["Tên trên thẻ", "Employee name", "Tên nhân viên"]);
  const tripDateColumn = findHeader(headers, ["Bắt đầu (UTC+7)", "Bắt đầu", "Ngày sử dụng", "Trip date"]);
  const pricesColumn = findHeader(headers, ["Tổng thanh toán", "Prices", "Tổng tiền", "Amount"]);
  const addressFromColumn = findHeader(headers, ["Điểm đón", "Address From", "Pick up"]);
  const addressToColumn = findHeader(headers, ["Điểm trả", "Address To", "Drop off"]);
  const taxiNameValue = isXanhSmPartner(taxiPartner) ? "Xanh SM" : taxiPartner;

  return configFromEntries([
    constantEntry("Taxi Partner", taxiPartner, "Taxi Partner is supplied by the user."),
    columnOrBlankEntry("Taxi Code", taxiCodeColumn, "Default rule matched Taxi Code."),
    columnOrBlankEntry(TAXI_CARD_COLUMN, taxiCardColumn, "Default rule prefers Mã NV, then Mã thẻ."),
    constantEntry("Taxi Name", taxiNameValue, "Taxi Name defaulted from Taxi Partner."),
    columnOrBlankEntry("Employee name", employeeNameColumn, "Default rule matched employee name."),
    columnOrBlankEntry("Trip date", tripDateColumn, "Default rule matched trip date."),
    columnOrBlankEntry("Prices", pricesColumn, "Default rule matched total payment."),
    columnOrBlankEntry("Address From", addressFromColumn, "Default rule matched pickup address."),
    columnOrBlankEntry("Address To", addressToColumn, "Default rule matched dropoff address.")
  ]);
}

export function mergeMappingWithDefaults(
  aiEntries: MappingEntry[] | undefined,
  headers: string[],
  taxiPartner: string
): { mapping: MappingConfig; warnings: string[] } {
  const defaults = buildDefaultMapping(headers, taxiPartner);
  const warnings: string[] = [];
  const mapping: MappingConfig = { ...defaults };

  for (const entry of aiEntries ?? []) {
    if (!STANDARD_COLUMNS.includes(entry.standardColumn)) {
      continue;
    }

    if (entry.standardColumn === "Taxi Partner") {
      continue;
    }

    if (entry.sourceType === "column") {
      const sourceColumn = findExactHeader(headers, entry.sourceColumn ?? "");
      if (!sourceColumn) {
        warnings.push(`AI mapped ${entry.standardColumn} to a missing column.`);
        continue;
      }

      mapping[entry.standardColumn] = {
        ...entry,
        sourceColumn,
        constantValue: null
      };
      continue;
    }

    if (entry.sourceType === "constant") {
      mapping[entry.standardColumn] = {
        ...entry,
        sourceColumn: null,
        constantValue: entry.constantValue ?? ""
      };
      continue;
    }

    mapping[entry.standardColumn] = {
      ...entry,
      sourceColumn: null,
      constantValue: null
    };
  }

  mapping["Taxi Partner"] = constantEntry(
    "Taxi Partner",
    taxiPartner,
    "Taxi Partner is supplied by the user."
  );
  preventTaxiCardFromUsingTaxiCode(mapping, defaults, warnings);

  return { mapping, warnings };
}

export function transformRows(rows: RawRow[], mapping: MappingConfig): TransformResult {
  const transformed: StandardRow[] = [];
  let skippedCount = 0;

  for (const row of rows) {
    const standardRow = STANDARD_COLUMNS.reduce<Partial<StandardRow>>((acc, column) => {
      const entry = mapping[column];
      acc[column] = formatValueForColumn(column, readMappedValue(row, entry));
      return acc;
    }, {}) as StandardRow;

    if (isValidTripRow(row, standardRow)) {
      transformed.push(standardRow);
    } else {
      skippedCount += 1;
    }
  }

  return { rows: transformed, skippedCount };
}

export function createSubmitPayload(
  taxiPartner: string,
  fileName: string,
  mapping: MappingConfig,
  rows: StandardRow[]
): SubmitPayload {
  return {
    taxiPartner,
    fileName,
    mapping,
    rowCount: rows.length,
    rows
  };
}

export function findHeader(headers: string[], candidates: string[]): string | null {
  const normalizedCandidates = candidates.map(normalizeKey);
  const exact = headers.find((header) => normalizedCandidates.includes(normalizeKey(header)));
  if (exact) {
    return exact;
  }

  return (
    headers.find((header) => {
      const normalizedHeader = normalizeKey(header);
      return normalizedCandidates.some(
        (candidate) => normalizedHeader.includes(candidate) || candidate.includes(normalizedHeader)
      );
    }) ?? null
  );
}

export function formatTripDate(value: CellValue): string {
  if (value === undefined || value === null || value === "") {
    return "";
  }

  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return formatDateParts(value.getFullYear(), value.getMonth() + 1, value.getDate());
  }

  if (typeof value === "number") {
    const parsed = XLSX.SSF.parse_date_code(value);
    if (parsed) {
      return formatDateParts(parsed.y, parsed.m, parsed.d);
    }
  }

  const text = String(value).trim();
  const isoMatch = text.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
  if (isoMatch) {
    return formatDateParts(Number(isoMatch[1]), Number(isoMatch[2]), Number(isoMatch[3]));
  }

  const vnMatch = text.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{4})/);
  if (vnMatch) {
    return formatDateParts(Number(vnMatch[3]), Number(vnMatch[2]), Number(vnMatch[1]));
  }

  const parsedDate = new Date(text);
  if (!Number.isNaN(parsedDate.getTime())) {
    return formatDateParts(parsedDate.getFullYear(), parsedDate.getMonth() + 1, parsedDate.getDate());
  }

  return text;
}

export function formatPrice(value: CellValue): number | "" {
  if (value === undefined || value === null || value === "") {
    return "";
  }

  if (typeof value === "number" && Number.isFinite(value)) {
    return Math.round(value);
  }

  const parsed = parseLocalizedNumber(String(value));
  return Number.isFinite(parsed) ? Math.round(parsed) : "";
}

export function stringifyCell(value: CellValue): string {
  if (value === undefined || value === null) {
    return "";
  }

  if (value instanceof Date) {
    return formatTripDate(value);
  }

  if (typeof value === "boolean") {
    return value ? "TRUE" : "FALSE";
  }

  return String(value).trim();
}

function configFromEntries(entries: MappingEntry[]): MappingConfig {
  return STANDARD_COLUMNS.reduce<Partial<MappingConfig>>((config, column) => {
    const entry = entries.find((candidate) => candidate.standardColumn === column);
    config[column] = entry ?? blankEntry(column, "No default mapping was found.");
    return config;
  }, {}) as MappingConfig;
}

function columnOrBlankEntry(
  standardColumn: StandardColumn,
  sourceColumn: string | null,
  reason: string
): MappingEntry {
  if (!sourceColumn) {
    return blankEntry(standardColumn, "No matching Excel column was found.");
  }

  return {
    standardColumn,
    sourceType: "column",
    sourceColumn,
    constantValue: null,
    confidence: 0.82,
    reason
  };
}

function constantEntry(
  standardColumn: StandardColumn,
  value: string,
  reason: string
): MappingEntry {
  return {
    standardColumn,
    sourceType: "constant",
    sourceColumn: null,
    constantValue: value,
    confidence: 1,
    reason
  };
}

function blankEntry(standardColumn: StandardColumn, reason: string): MappingEntry {
  return {
    standardColumn,
    sourceType: "blank",
    sourceColumn: null,
    constantValue: null,
    confidence: 0,
    reason
  };
}

function findExactHeader(headers: string[], header: string): string | null {
  const normalizedTarget = normalizeKey(header);
  return headers.find((candidate) => normalizeKey(candidate) === normalizedTarget) ?? null;
}

function preventTaxiCardFromUsingTaxiCode(
  mapping: MappingConfig,
  defaults: MappingConfig,
  warnings: string[]
): void {
  const taxiCard = mapping[TAXI_CARD_COLUMN];
  const taxiCode = mapping["Taxi Code"];

  if (
    taxiCard.sourceType === "column" &&
    taxiCode.sourceType === "column" &&
    taxiCard.sourceColumn &&
    taxiCard.sourceColumn === taxiCode.sourceColumn
  ) {
    mapping[TAXI_CARD_COLUMN] = defaults[TAXI_CARD_COLUMN];
    warnings.push("Taxi Card could not use the same source column as Taxi Code.");
  }
}

function isXanhSmPartner(taxiPartner: string): boolean {
  return normalizeKey(taxiPartner) === "xanhsm";
}

function readMappedValue(row: RawRow, entry: MappingEntry): CellValue {
  if (entry.sourceType === "constant") {
    return entry.constantValue ?? "";
  }

  if (entry.sourceType === "blank") {
    return "";
  }

  if (!entry.sourceColumn) {
    return "";
  }

  return row[entry.sourceColumn] ?? "";
}

function formatValueForColumn(column: StandardColumn, value: CellValue): string | number {
  if (column === "Trip date") {
    return formatTripDate(value);
  }

  if (column === "Prices") {
    return formatPrice(value);
  }

  return stringifyCell(value);
}

function isValidTripRow(rawRow: RawRow, standardRow: StandardRow): boolean {
  return (
    hasOutputValue(standardRow["Taxi Code"]) ||
    hasOutputValue(standardRow["Prices"]) ||
    hasOutputValue(findSttValue(rawRow))
  );
}

function hasOutputValue(value: CellValue | string | number): boolean {
  if (value === undefined || value === null || value === "") {
    return false;
  }

  return String(value).trim().length > 0;
}

function findSttValue(row: RawRow): CellValue {
  const sttKey = Object.keys(row).find((key) => normalizeKey(key) === "stt");
  return sttKey ? row[sttKey] : "";
}

function formatDateParts(year: number, month: number, day: number): string {
  if (!year || !month || !day) {
    return "";
  }

  return `${pad(day)}/${pad(month)}/${year}`;
}

function pad(value: number): string {
  return String(value).padStart(2, "0");
}

function parseLocalizedNumber(value: string): number {
  let cleaned = value.replace(/[^\d,.-]/g, "").trim();
  if (!cleaned) {
    return Number.NaN;
  }

  const lastComma = cleaned.lastIndexOf(",");
  const lastDot = cleaned.lastIndexOf(".");

  if (lastComma !== -1 && lastDot !== -1) {
    cleaned =
      lastComma > lastDot
        ? cleaned.replace(/\./g, "").replace(",", ".")
        : cleaned.replace(/,/g, "");
  } else if (lastComma !== -1) {
    const decimals = cleaned.length - lastComma - 1;
    cleaned = decimals > 0 && decimals <= 2 ? cleaned.replace(",", ".") : cleaned.replace(/,/g, "");
  } else if ((cleaned.match(/\./g) ?? []).length > 1) {
    cleaned = cleaned.replace(/\./g, "");
  }

  return Number(cleaned);
}
