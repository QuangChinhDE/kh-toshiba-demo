import { z } from "zod";
import { STANDARD_COLUMNS } from "./domain";

export const StandardColumnSchema = z.enum(STANDARD_COLUMNS);

export const MappingEntrySchema = z.object({
  standardColumn: StandardColumnSchema,
  sourceType: z.enum(["column", "constant", "blank"]),
  sourceColumn: z.string().nullable().optional(),
  constantValue: z.string().nullable().optional(),
  confidence: z.number().min(0).max(1).optional(),
  reason: z.string().optional()
});

export const MappingAnalysisSchema = z.object({
  mappings: z.array(MappingEntrySchema),
  warnings: z.array(z.string()).default([])
});

export const MappingAnalysisJsonSchema = {
  type: "object",
  additionalProperties: false,
  properties: {
    mappings: {
      type: "array",
      items: {
        type: "object",
        additionalProperties: false,
        properties: {
          standardColumn: {
            type: "string",
            enum: STANDARD_COLUMNS
          },
          sourceType: {
            type: "string",
            enum: ["column", "constant", "blank"]
          },
          sourceColumn: {
            type: ["string", "null"]
          },
          constantValue: {
            type: ["string", "null"]
          },
          confidence: {
            type: "number",
            minimum: 0,
            maximum: 1
          },
          reason: {
            type: "string"
          }
        },
        required: [
          "standardColumn",
          "sourceType",
          "sourceColumn",
          "constantValue",
          "confidence",
          "reason"
        ]
      }
    },
    warnings: {
      type: "array",
      items: {
        type: "string"
      }
    }
  },
  required: ["mappings", "warnings"]
} as const;
