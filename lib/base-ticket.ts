import { STANDARD_COLUMNS, type StandardColumn, type StandardRow } from "./domain";

const DEFAULT_TICKET_LINK_BASE = "https://service.base.vn/services/tickets";

export function encodeRowsForBase(rows: StandardRow[]): string {
  const table = rows.map((row) =>
    STANDARD_COLUMNS.map((column) => stringifyForBase(row[column]))
  );
  return Buffer.from(stringifyForBaseJson(table), "utf8").toString("base64");
}

export function extractTicketUrl(responseBody: unknown, linkBase?: string | null): string | null {
  const directUrl = findTicketUrl(responseBody);
  if (directUrl) {
    return directUrl;
  }

  const ticketId = extractTicketRootId(responseBody) ?? findTicketId(responseBody);
  if (!ticketId) {
    return null;
  }

  const base = (linkBase || DEFAULT_TICKET_LINK_BASE).replace(/\/+$/, "");
  return `${base}/${encodeURIComponent(ticketId)}`;
}

export function extractTicketRootId(responseBody: unknown): string | null {
  return findTicketRootId(responseBody) ?? findTicketId(responseBody);
}

function stringifyForBase(value: StandardRow[StandardColumn]): string {
  if (value === undefined || value === null) {
    return "";
  }

  return String(value);
}

function stringifyForBaseJson(value: unknown): string {
  return JSON.stringify(value)
    .replace(/\//g, "\\/")
    .replace(/[\u007f-\uffff]/g, (char) =>
      `\\u${char.charCodeAt(0).toString(16).padStart(4, "0")}`
    );
}

function findTicketUrl(value: unknown): string | null {
  if (typeof value === "string") {
    const match = value.match(/https?:\/\/[^\s"'<>]+\/services\/tickets\/[^\s"'<>]+/i);
    return match?.[0] ?? null;
  }

  if (Array.isArray(value)) {
    for (const item of value) {
      const found = findTicketUrl(item);
      if (found) {
        return found;
      }
    }
  }

  if (isRecord(value)) {
    for (const nested of Object.values(value)) {
      const found = findTicketUrl(nested);
      if (found) {
        return found;
      }
    }
  }

  return null;
}

function findTicketId(value: unknown): string | null {
  if (!isRecord(value)) {
    if (Array.isArray(value)) {
      for (const item of value) {
        const found = findTicketId(item);
        if (found) {
          return found;
        }
      }
    }

    return null;
  }

  const preferredKeys = [
    "ticket_id",
    "ticketId",
    "ticket",
    "id",
    "_id",
    "record_id",
    "recordId"
  ];

  for (const key of preferredKeys) {
    const candidate = value[key];
    if (typeof candidate === "string" || typeof candidate === "number") {
      return String(candidate);
    }
  }

  for (const nested of Object.values(value)) {
    const found = findTicketId(nested);
    if (found) {
      return found;
    }
  }

  return null;
}

function findTicketRootId(value: unknown): string | null {
  if (!isRecord(value)) {
    if (Array.isArray(value)) {
      for (const item of value) {
        const found = findTicketRootId(item);
        if (found) {
          return found;
        }
      }
    }

    return null;
  }

  const preferredKeys = ["root_id", "rootId", "root_ticket_id", "rootTicketId"];

  for (const key of preferredKeys) {
    const candidate = value[key];
    if (typeof candidate === "string" || typeof candidate === "number") {
      return String(candidate);
    }
  }

  for (const nested of Object.values(value)) {
    const found = findTicketRootId(nested);
    if (found) {
      return found;
    }
  }

  return null;
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}
