import * as XLSX from "xlsx";
import type { CellValue, ParsedSheet, ParsedWorkbook, RawRow } from "./domain";

const HEADER_SCAN_LIMIT = 30;

export function parseWorkbookFromArrayBuffer(
  buffer: ArrayBuffer | Uint8Array,
  fileName = "workbook.xlsx"
): ParsedWorkbook {
  const bytes = buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer);
  const workbook = XLSX.read(bytes, {
    type: "array",
    cellDates: true,
    dense: false
  });

  const sheets = workbook.SheetNames.map((sheetName) => {
    const worksheet = workbook.Sheets[sheetName];
    const matrix = XLSX.utils.sheet_to_json<CellValue[]>(worksheet, {
      header: 1,
      defval: "",
      raw: true,
      blankrows: false
    }) as CellValue[][];

    return parseSheetMatrix(sheetName, matrix);
  });

  return { fileName, sheets };
}

export function parseSheetMatrix(sheetName: string, matrix: CellValue[][]): ParsedSheet {
  const headerRowIndex = findHeaderRowIndex(matrix);
  const headerRow = matrix[headerRowIndex] ?? [];
  const headers = createUniqueHeaders(headerRow);
  const dataRows = matrix
    .slice(headerRowIndex + 1)
    .filter((row) => !isBlankRow(row))
    .map((row) => rowToRecord(headers, row));

  return {
    name: sheetName,
    headers,
    rows: dataRows,
    headerRowIndex,
    rowCount: dataRows.length
  };
}

export function getSheetByName(workbook: ParsedWorkbook, sheetName?: string | null): ParsedSheet {
  if (sheetName) {
    const selected = workbook.sheets.find((sheet) => sheet.name === sheetName);
    if (selected) {
      return selected;
    }
  }

  const firstSheet = workbook.sheets[0];
  if (!firstSheet) {
    throw new Error("Workbook does not contain any sheets.");
  }

  return firstSheet;
}

export function getSampleRows(rows: RawRow[], count = 15): RawRow[] {
  return rows.slice(0, count);
}

function findHeaderRowIndex(matrix: CellValue[][]): number {
  let bestIndex = 0;
  let bestScore = Number.NEGATIVE_INFINITY;
  const scanLength = Math.min(matrix.length, HEADER_SCAN_LIMIT);

  for (let index = 0; index < scanLength; index += 1) {
    const row = matrix[index] ?? [];
    const nonEmptyCount = row.filter(hasCellValue).length;
    const keywordScore = row.reduce<number>((score, cell) => {
      const normalized = normalizeHeader(String(cell ?? ""));
      if (
        normalized === "stt" ||
        normalized.includes("ma dat chuyen") ||
        normalized.includes("ngay su dung") ||
        normalized.includes("tong thanh toan")
      ) {
        return score + 12;
      }
      return score;
    }, 0);
    const score = nonEmptyCount + keywordScore;

    if (score > bestScore) {
      bestScore = score;
      bestIndex = index;
    }
  }

  return bestIndex;
}

function createUniqueHeaders(headerRow: CellValue[]): string[] {
  const seen = new Map<string, number>();

  return headerRow.map((cell, index) => {
    const base = stringifyCell(cell).trim() || `Column ${index + 1}`;
    const count = seen.get(base) ?? 0;
    seen.set(base, count + 1);
    return count === 0 ? base : `${base} (${count + 1})`;
  });
}

function rowToRecord(headers: string[], row: CellValue[]): RawRow {
  return headers.reduce<RawRow>((record, header, index) => {
    record[header] = normalizeCellValue(row[index]);
    return record;
  }, {});
}

function normalizeCellValue(value: CellValue): CellValue {
  if (value === undefined || value === null) {
    return "";
  }

  if (typeof value === "string") {
    return value.trim();
  }

  return value;
}

function isBlankRow(row: CellValue[]): boolean {
  return row.every((cell) => !hasCellValue(cell));
}

function hasCellValue(value: CellValue): boolean {
  return stringifyCell(value).trim().length > 0;
}

function stringifyCell(value: CellValue): string {
  if (value === undefined || value === null) {
    return "";
  }

  if (value instanceof Date) {
    return value.toISOString();
  }

  return String(value);
}

function normalizeHeader(value: string): string {
  return value
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, " ")
    .trim();
}
