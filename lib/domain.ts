export const STANDARD_COLUMNS = [
  "Taxi Partner",
  "Taxi Code",
  "Taxi Card/ Mã nhân viên/ Mã người đi",
  "Taxi Name",
  "Employee name",
  "Trip date",
  "Prices",
  "Address From",
  "Address To"
] as const;

export type StandardColumn = (typeof STANDARD_COLUMNS)[number];

export type SourceType = "column" | "constant" | "blank";

export type CellValue = string | number | boolean | Date | null | undefined;

export type RawRow = Record<string, CellValue>;

export type ParsedSheet = {
  name: string;
  headers: string[];
  rows: RawRow[];
  headerRowIndex: number;
  rowCount: number;
};

export type ParsedWorkbook = {
  fileName: string;
  sheets: ParsedSheet[];
};

export type MappingEntry = {
  standardColumn: StandardColumn;
  sourceType: SourceType;
  sourceColumn?: string | null;
  constantValue?: string | null;
  confidence?: number;
  reason?: string;
};

export type MappingConfig = Record<StandardColumn, MappingEntry>;

export type StandardRow = Record<StandardColumn, string | number>;

export type TransformResult = {
  rows: StandardRow[];
  skippedCount: number;
};

export type AnalyzeMappingResponse = {
  aiUsed: boolean;
  model: string | null;
  fileName: string;
  sheetName: string;
  headerRowIndex: number;
  headers: string[];
  standardColumns: StandardColumn[];
  sampleRows: RawRow[];
  rowCount: number;
  mapping: MappingConfig;
  warnings: string[];
};

export type SubmitPayload = {
  taxiPartner: string;
  fileName: string;
  mapping: MappingConfig;
  rowCount: number;
  rows: StandardRow[];
};
