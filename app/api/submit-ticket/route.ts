import { NextResponse } from "next/server";
import * as XLSX from "xlsx";
import { z } from "zod";
import { extractTicketRootId, extractTicketUrl } from "@/lib/base-ticket";
import { STANDARD_COLUMNS } from "@/lib/domain";
import {
  buildExportFileName,
  buildStandardExportTable,
  STANDARD_EXPORT_MIME_TYPE,
  STANDARD_EXPORT_SHEET_NAME
} from "@/lib/standard-export";

export const runtime = "nodejs";

const SubmitTicketSchema = z.object({
  name: z.string().trim().min(1, "Ticket name is required."),
  username: z.string().trim().min(1, "Username is required."),
  taxiPartner: z.string().trim().optional(),
  rows: z
    .array(
      z.object(
        Object.fromEntries(
          STANDARD_COLUMNS.map((column) => [column, z.union([z.string(), z.number()])])
        ) as Record<(typeof STANDARD_COLUMNS)[number], z.ZodUnion<[z.ZodString, z.ZodNumber]>>
      )
    )
    .min(1, "At least one output row is required.")
});

type BaseSubmitConfig = {
  urlApi: string;
  editUrlApi: string;
  accessTokenV2: string;
  serviceId: string;
  blockId: string;
  fileFieldId?: string;
  ticketLinkBase?: string;
};

type SubmitTicketBody = z.infer<typeof SubmitTicketSchema>;

export async function POST(request: Request) {
  try {
    const config = readBaseSubmitConfig();
    if (!config) {
      return NextResponse.json(
        {
          error:
            "Base API is not configured. Please set url_api, access_token_v2, service_id, and block_id in .env."
        },
        { status: 500 }
      );
    }

    const body = SubmitTicketSchema.parse(await request.json());
    const excelFileName = buildExportFileName(body.taxiPartner || body.name);
    const excelBuffer = buildStandardExcelBuffer(body.rows);
    const form = new URLSearchParams({
      access_token_v2: config.accessTokenV2,
      service_id: config.serviceId,
      block_id: config.blockId,
      name: body.name,
      username: body.username
    });
    const baseRequestDebug = buildRequestDebug(
      body,
      config,
      excelFileName,
      excelBuffer.length,
      undefined,
      config.fileFieldId ?? "service_file"
    );

    const createResponse = await fetch(config.urlApi, {
      method: "POST",
      headers: {
        "Content-Type": "application/x-www-form-urlencoded"
      },
      body: form
    });

    const createResponseText = await createResponse.text();
    const createResponseBody = parsePossiblyJson(createResponseText);
    const createBaseError = extractBaseError(createResponseBody);
    const createResponseDebug = {
      status: createResponse.status,
      ok: createResponse.ok,
      body: sanitizeBaseResponse(createResponseBody)
    };
    const createResponseSummary = summarizeBaseResponse(createResponseDebug, createResponseBody);

    if (!createResponse.ok || createBaseError) {
      const baseMessage = createBaseError ?? extractBaseMessage(createResponseBody);
      return NextResponse.json(
        {
          error: baseMessage ? `Base create failed: ${baseMessage}` : "Base API request failed.",
          status: createResponse.status,
          details: sanitizeBaseResponse(createResponseBody),
          debug: {
            request: baseRequestDebug,
            response: {
              create: createResponseDebug
            },
            responseSummary: {
              create: createResponseSummary
            }
          }
        },
        { status: 502 }
      );
    }

    const rootId = extractTicketRootId(createResponseBody);
    if (!rootId) {
      const baseMessage = extractBaseMessage(createResponseBody);
      return NextResponse.json(
        {
          error: baseMessage
            ? `Base create failed: ${baseMessage}`
            : "Base create response did not include root_id.",
          status: createResponse.status,
          details: sanitizeBaseResponse(createResponseBody),
          debug: {
            request: baseRequestDebug,
            response: {
              create: createResponseDebug
            },
            responseSummary: {
              create: createResponseSummary
            }
          }
        },
        { status: 502 }
      );
    }

    await delay(2000);

    const fileFieldId =
      config.fileFieldId ?? findUploadFileFieldId(createResponseSummary.formFields) ?? "service_file";
    const requestDebug = buildRequestDebug(
      body,
      config,
      excelFileName,
      excelBuffer.length,
      rootId,
      fileFieldId
    );
    const editForm = new FormData();
    editForm.append(
      `${fileFieldId}[]`,
      new Blob([new Uint8Array(excelBuffer)], { type: STANDARD_EXPORT_MIME_TYPE }),
      excelFileName
    );
    editForm.append("access_token_v2", config.accessTokenV2);
    editForm.append("service_id", config.serviceId);
    editForm.append("ticket_id", rootId);
    editForm.append("username", body.username);
    editForm.append("custom_field_ids", fileFieldId);

    const editResponse = await fetch(config.editUrlApi, {
      method: "POST",
      body: editForm
    });

    const editResponseText = await editResponse.text();
    const editResponseBody = parsePossiblyJson(editResponseText);
    const editBaseError = extractBaseError(editResponseBody);
    const editResponseDebug = {
      status: editResponse.status,
      ok: editResponse.ok,
      body: sanitizeBaseResponse(editResponseBody)
    };
    const editResponseSummary = summarizeBaseResponse(editResponseDebug, editResponseBody);

    if (!editResponse.ok || editBaseError) {
      const baseMessage = editBaseError ?? extractBaseMessage(editResponseBody);
      return NextResponse.json(
        {
          error: baseMessage
            ? `Base edit custom fields failed: ${baseMessage}`
            : "Base edit custom fields request failed.",
          status: editResponse.status,
          details: sanitizeBaseResponse(editResponseBody),
          debug: {
            request: requestDebug,
            response: {
              create: createResponseDebug,
              edit: editResponseDebug
            },
            responseSummary: {
              create: createResponseSummary,
              edit: editResponseSummary
            }
          }
        },
        { status: 502 }
      );
    }

    const ticketUrl = extractTicketUrl({ root_id: rootId }, config.ticketLinkBase);

    return NextResponse.json({
      ok: true,
      ticketUrl,
      rootId,
      rowCount: body.rows.length,
      response: {
        create: sanitizeBaseResponse(createResponseBody),
        edit: sanitizeBaseResponse(editResponseBody)
      },
      fileReceived: checkFileFieldReceived(editResponseSummary.formFields, fileFieldId),
      debug: {
        request: requestDebug,
        response: {
          create: createResponseDebug,
          edit: editResponseDebug
        },
        responseSummary: {
          create: createResponseSummary,
          edit: editResponseSummary
        }
      }
    });
  } catch (error) {
    const message = error instanceof Error ? error.message : "Unknown submit error";
    return NextResponse.json({ error: message }, { status: 400 });
  }
}

function readBaseSubmitConfig(): BaseSubmitConfig | null {
  const urlApi = getEnv("url_api");
  const accessTokenV2 = getEnv("access_token_v2");
  const serviceId = getEnv("service_id");
  const blockId = getEnv("block_id");

  if (!urlApi || !accessTokenV2 || !serviceId || !blockId) {
    return null;
  }

  return {
    urlApi,
    editUrlApi: normalizeEditUrlHost(getEnv("edit_url_api") ?? deriveEditUrl(urlApi), urlApi),
    accessTokenV2,
    serviceId,
    blockId,
    fileFieldId: getEnv("file_field_id"),
    ticketLinkBase: getEnv("ticket_link_base")
  };
}

function delay(ms: number): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

function deriveEditUrl(createUrl: string): string {
  try {
    const url = new URL(createUrl);
    url.pathname = url.pathname.replace(/\/ticket\/create\/?$/i, "/ticket/edit.custom.fields");
    return url.toString();
  } catch {
    return createUrl.replace(/\/ticket\/create\/?$/i, "/ticket/edit.custom.fields");
  }
}

function normalizeEditUrlHost(editUrl: string, createUrl: string): string {
  try {
    const normalizedEditUrl = new URL(editUrl);
    const normalizedCreateUrl = new URL(createUrl);
    normalizedEditUrl.protocol = normalizedCreateUrl.protocol;
    normalizedEditUrl.host = normalizedCreateUrl.host;
    return normalizedEditUrl.toString();
  } catch {
    return editUrl;
  }
}

function getEnv(name: string): string | undefined {
  return process.env[name] || process.env[name.toUpperCase()];
}

function parsePossiblyJson(value: string): unknown {
  try {
    return JSON.parse(value);
  } catch {
    return value;
  }
}

function sanitizeBaseResponse(value: unknown): unknown {
  if (typeof value === "string") {
    return value.length > 1200 ? `${value.slice(0, 1200)}...` : value;
  }

  return value;
}

function extractBaseMessage(value: unknown): string | null {
  if (typeof value === "string") {
    const stripped = stripHtml(value).trim();
    return stripped || null;
  }

  if (!isRecord(value)) {
    return null;
  }

  const message = value.message;
  if (typeof message === "string" && message.trim()) {
    return stripHtml(message).trim();
  }

  return null;
}

function extractBaseError(value: unknown): string | null {
  if (!isRecord(value)) {
    return null;
  }

  if (value.code === 0 || value.code === "0") {
    return extractBaseMessage(value) ?? "Base API returned code 0.";
  }

  return null;
}

type BaseResponseDebug = {
  status: number;
  ok: boolean;
  body: unknown;
};

type BaseFormFieldSummary = {
  id: string;
  name: string;
  type: string;
  hasValue: boolean;
  valuePreview?: string;
  displayPreview?: string;
  filesCount?: number;
};

function summarizeBaseResponse(debug: BaseResponseDebug, body: unknown) {
  return {
    status: debug.status,
    ok: debug.ok,
    code: isRecord(body) ? body.code ?? null : null,
    message: extractBaseMessage(body),
    rootId: extractTicketRootId(body),
    formFields: collectFormFieldSummaries(body)
  };
}

function collectFormFieldSummaries(value: unknown): BaseFormFieldSummary[] {
  const fields: BaseFormFieldSummary[] = [];
  collectFormFields(value, fields, 0);
  return fields;
}

function collectFormFields(value: unknown, fields: BaseFormFieldSummary[], depth: number) {
  if (depth > 8 || value === null || value === undefined) {
    return;
  }

  if (Array.isArray(value)) {
    for (const item of value) {
      collectFormFields(item, fields, depth + 1);
    }
    return;
  }

  if (!isRecord(value)) {
    return;
  }

  if (Array.isArray(value.form)) {
    for (const item of value.form) {
      const summary = summarizeFormField(item);
      if (summary) {
        fields.push(summary);
      }
    }
  }

  for (const nested of Object.values(value)) {
    collectFormFields(nested, fields, depth + 1);
  }
}

function summarizeFormField(value: unknown): BaseFormFieldSummary | null {
  if (!isRecord(value)) {
    return null;
  }

  const id = stringValue(value.id);
  if (!id) {
    return null;
  }

  const valuePreview = previewString(value.value);
  const displayPreview = previewString(value.display);
  const filesCount = Array.isArray(value.files) ? value.files.length : undefined;

  return {
    id,
    name: stringValue(value.name),
    type: stringValue(value.type),
    hasValue: Boolean(valuePreview || displayPreview || filesCount),
    valuePreview,
    displayPreview,
    filesCount
  };
}

function checkFileFieldReceived(fields: BaseFormFieldSummary[], fieldId: string): boolean | null {
  const field = fields.find((item) => item.id === fieldId);
  if (!field) {
    return null;
  }

  if (field.filesCount || field.valuePreview || field.displayPreview) {
    return true;
  }

  return null;
}

function findUploadFileFieldId(fields: BaseFormFieldSummary[]): string | null {
  const fileField = fields.find((field) => field.type === "filebox" || field.type === "file");
  return fileField?.id ?? null;
}

function stringValue(value: unknown): string {
  if (typeof value === "string") {
    return value;
  }

  if (typeof value === "number") {
    return String(value);
  }

  return "";
}

function previewString(value: unknown): string | undefined {
  const text = stringValue(value).trim();
  if (!text) {
    return undefined;
  }

  return text.length > 160 ? `${text.slice(0, 160)}...` : text;
}

function stripHtml(value: string): string {
  return value.replace(/<[^>]*>/g, "");
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

function buildStandardExcelBuffer(rows: SubmitTicketBody["rows"]): Buffer {
  const worksheet = XLSX.utils.aoa_to_sheet(buildStandardExportTable(rows));
  const workbook = XLSX.utils.book_new();

  XLSX.utils.book_append_sheet(workbook, worksheet, STANDARD_EXPORT_SHEET_NAME);
  return XLSX.write(workbook, {
    bookType: "xlsx",
    type: "buffer"
  }) as Buffer;
}

function buildRequestDebug(
  body: SubmitTicketBody,
  config: BaseSubmitConfig,
  excelFileName: string,
  excelSizeBytes: number,
  rootId?: string,
  fileFieldId = "service_file"
) {
  return {
    create: {
      method: "POST",
      url: config.urlApi,
      contentType: "application/x-www-form-urlencoded",
      body: {
        access_token_v2: maskSecret(config.accessTokenV2),
        service_id: config.serviceId,
        block_id: config.blockId,
        name: body.name,
        username: body.username
      }
    },
    edit: {
      method: "POST",
      url: config.editUrlApi,
      contentType: "multipart/form-data",
      fields: {
        [`${fileFieldId}[]`]: {
          fileName: excelFileName,
          contentType: STANDARD_EXPORT_MIME_TYPE,
          sizeBytes: excelSizeBytes
        },
        access_token_v2: maskSecret(config.accessTokenV2),
        service_id: config.serviceId,
        ticket_id: rootId ?? "(after create root_id)",
        username: body.username,
        custom_field_ids: fileFieldId
      }
    },
    meta: {
      rowCount: body.rows.length,
      sheetName: STANDARD_EXPORT_SHEET_NAME
    }
  };
}

function maskSecret(value: string): string {
  if (value.length <= 8) {
    return "***";
  }

  return `${value.slice(0, 4)}...${value.slice(-4)}`;
}
