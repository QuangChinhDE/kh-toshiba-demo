import fs from "node:fs/promises";
import path from "node:path";
import { NextResponse } from "next/server";
import OpenAI from "openai";
import { STANDARD_COLUMNS, type AnalyzeMappingResponse, type StandardColumn } from "@/lib/domain";
import { getSampleRows, getSheetByName, parseWorkbookFromArrayBuffer } from "@/lib/excel";
import { buildDefaultMapping, mergeMappingWithDefaults } from "@/lib/mapping";
import { MappingAnalysisJsonSchema, MappingAnalysisSchema } from "@/lib/schemas";

export const runtime = "nodejs";

const DEFAULT_MODEL = "gpt-3.5-turbo";
const MAX_UPLOAD_BYTES = 10 * 1024 * 1024;
const RATE_LIMIT_WINDOW_MS = 10 * 60 * 1000;
const RATE_LIMIT_MAX_REQUESTS = 30;
const rateLimitBuckets = new Map<string, { count: number; resetAt: number }>();

type UploadedFile = {
  name?: string;
  size?: number;
  arrayBuffer: () => Promise<ArrayBuffer>;
};
type MappingContext = {
  businessRulesPrompt: string;
  taxiPartner: string;
  standardColumns: StandardColumn[];
  excelHeaders: string[];
  sampleRows: unknown[];
  rules: string[];
};

export async function POST(request: Request) {
  try {
    const rateLimitResponse = checkRateLimit(request);
    if (rateLimitResponse) {
      return rateLimitResponse;
    }

    const formData = await request.formData();
    const file = formData.get("file");
    const taxiPartner = String(formData.get("taxiPartner") ?? "").trim();
    const sheetName = String(formData.get("sheetName") ?? "").trim();
    const openAiApiKey = String(formData.get("openAiApiKey") ?? "").trim();
    const model = String(formData.get("openAiModel") ?? "").trim() || DEFAULT_MODEL;

    if (!isUploadedFile(file)) {
      return NextResponse.json({ error: "Excel file is required." }, { status: 400 });
    }

    if (!taxiPartner) {
      return NextResponse.json({ error: "Taxi Partner is required." }, { status: 400 });
    }

    if (typeof file.size === "number" && file.size > MAX_UPLOAD_BYTES) {
      return NextResponse.json(
        { error: "Excel file is too large. Maximum size is 10 MB." },
        { status: 413 }
      );
    }

    const fileName = file.name ?? "upload.xlsx";
    const workbook = parseWorkbookFromArrayBuffer(await file.arrayBuffer(), fileName);
    const sheet = getSheetByName(workbook, sheetName);
    const standardColumns = await readStandardColumns();
    const sampleRows = getSampleRows(sheet.rows, 15);
    const promptTemplate = await readPromptTemplate();
    const fallbackMapping = buildDefaultMapping(sheet.headers, taxiPartner);

    if (!openAiApiKey) {
      return NextResponse.json(
        createResponse({
          aiUsed: false,
          model: null,
          fileName,
          sheetName: sheet.name,
          headerRowIndex: sheet.headerRowIndex,
          headers: sheet.headers,
          standardColumns,
          sampleRows,
          rowCount: sheet.rowCount,
          mapping: fallbackMapping,
          warnings: ["OpenAI API key was not provided. Default mapping rules were used."]
        })
      );
    }

    const openai = new OpenAI({ apiKey: openAiApiKey });
    const mappingContext: MappingContext = {
      businessRulesPrompt: promptTemplate,
      taxiPartner,
      standardColumns,
      excelHeaders: sheet.headers,
      sampleRows,
      rules: [
        "Taxi Partner must be a constant from user input.",
        "Taxi Card must prefer Mã NV, then Mã thẻ, and must not use Taxi Code.",
        "Use blank when a source column does not exist.",
        "For XanhSM, Taxi Name should be Xanh SM."
      ]
    };
    const parsed = await requestMappingAnalysis(openai, model, mappingContext);
    const merged = mergeMappingWithDefaults(parsed.mappings, sheet.headers, taxiPartner);

    return NextResponse.json(
      createResponse({
        aiUsed: true,
        model,
        fileName,
        sheetName: sheet.name,
        headerRowIndex: sheet.headerRowIndex,
        headers: sheet.headers,
        standardColumns,
        sampleRows,
        rowCount: sheet.rowCount,
        mapping: merged.mapping,
        warnings: [...parsed.warnings, ...merged.warnings]
      })
    );
  } catch (error) {
    const message = error instanceof Error ? error.message : "Unknown error";
    return NextResponse.json({ error: message }, { status: 500 });
  }
}

function createResponse(response: AnalyzeMappingResponse): AnalyzeMappingResponse {
  return response;
}

function isUploadedFile(value: unknown): value is UploadedFile {
  return (
    typeof value === "object" &&
    value !== null &&
    "arrayBuffer" in value &&
    typeof value.arrayBuffer === "function"
  );
}

async function requestMappingAnalysis(
  openai: OpenAI,
  model: string,
  mappingContext: MappingContext
) {
  if (usesLegacyChatCompletions(model)) {
    const completion = await openai.chat.completions.create({
      model,
      messages: [
        {
          role: "system",
          content: `${getMappingSystemPrompt()} Return a JSON object only, no markdown. The JSON shape must be {"mappings":[{"standardColumn":"...","sourceType":"column|constant|blank","sourceColumn":null,"constantValue":null,"confidence":0.8,"reason":"..."}],"warnings":[]}.`
        },
        {
          role: "user",
          content: JSON.stringify(mappingContext, null, 2)
        }
      ],
      response_format: { type: "json_object" },
      temperature: 0
    });
    const outputText = completion.choices[0]?.message?.content;

    if (!outputText) {
      throw new Error("OpenAI chat response did not include output text.");
    }

    return MappingAnalysisSchema.parse(JSON.parse(extractJsonObject(outputText)));
  }

  const aiResponse = await openai.responses.create({
    model,
    input: [
      {
        role: "system",
        content: getMappingSystemPrompt()
      },
      {
        role: "user",
        content: JSON.stringify(mappingContext, null, 2)
      }
    ],
    text: {
      format: {
        type: "json_schema",
        name: "excel_column_mapping",
        strict: true,
        schema: MappingAnalysisJsonSchema
      }
    }
  } as OpenAI.Responses.ResponseCreateParamsNonStreaming);

  return MappingAnalysisSchema.parse(JSON.parse(extractOutputText(aiResponse)));
}

function usesLegacyChatCompletions(model: string): boolean {
  return model.toLowerCase().startsWith("gpt-3.5");
}

function getMappingSystemPrompt(): string {
  return "You are a strict Excel-to-standard-column mapping engine. Return only JSON that matches the requested schema. Never invent source columns.";
}

function extractJsonObject(value: string): string {
  const trimmed = value.trim();
  const fenced = trimmed.match(/```(?:json)?\s*([\s\S]*?)```/i);
  if (fenced?.[1]) {
    return fenced[1].trim();
  }

  const firstBrace = trimmed.indexOf("{");
  const lastBrace = trimmed.lastIndexOf("}");
  if (firstBrace !== -1 && lastBrace !== -1 && lastBrace > firstBrace) {
    return trimmed.slice(firstBrace, lastBrace + 1);
  }

  return trimmed;
}

function checkRateLimit(request: Request): NextResponse | null {
  const key = getClientKey(request);
  const now = Date.now();
  const bucket = rateLimitBuckets.get(key);

  if (!bucket || bucket.resetAt <= now) {
    rateLimitBuckets.set(key, { count: 1, resetAt: now + RATE_LIMIT_WINDOW_MS });
    return null;
  }

  if (bucket.count >= RATE_LIMIT_MAX_REQUESTS) {
    return NextResponse.json(
      { error: "Too many mapping requests. Please try again later." },
      { status: 429 }
    );
  }

  bucket.count += 1;
  return null;
}

function getClientKey(request: Request): string {
  const headers = (request as Request & { headers?: Headers }).headers;
  if (!headers) {
    return "local";
  }

  const forwardedFor = headers.get("x-forwarded-for");
  if (forwardedFor) {
    return forwardedFor.split(",")[0]?.trim() || "unknown";
  }

  return headers.get("x-real-ip") ?? "local";
}

async function readPromptTemplate(): Promise<string> {
  try {
    return await fs.readFile(path.join(process.cwd(), "PROMPT MẪU.txt"), "utf8");
  } catch {
    return "";
  }
}

async function readStandardColumns(): Promise<StandardColumn[]> {
  try {
    const file = await fs.readFile(path.join(process.cwd(), "Cột chuẩn.xlsx"));
    const workbook = parseWorkbookFromArrayBuffer(file, "Cột chuẩn.xlsx");
    const firstSheet = workbook.sheets[0];
    const columns = firstSheet?.headers.filter((header): header is StandardColumn =>
      STANDARD_COLUMNS.includes(header as StandardColumn)
    );

    return columns?.length ? columns : [...STANDARD_COLUMNS];
  } catch {
    return [...STANDARD_COLUMNS];
  }
}

function extractOutputText(response: OpenAI.Responses.Response): string {
  if (response.output_text) {
    return response.output_text;
  }

  for (const item of response.output ?? []) {
    if (item.type !== "message") {
      continue;
    }

    for (const content of item.content ?? []) {
      if (content.type === "output_text") {
        return content.text;
      }
    }
  }

  throw new Error("OpenAI response did not include output text.");
}
