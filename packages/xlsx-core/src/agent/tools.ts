import { officeMessagesEn } from "@arcships/office-interaction";
import type {
  OfficeAgentToolCall,
  OfficeAgentToolDefinition,
  XlsxAgentToolName,
  XlsxAgentToolValidationResult,
} from "./types";

const RANGE_ARG_SCHEMA = {
  type: "string",
  description: "A1 cell or range reference (e.g. 'A1:D10' or 'Sheet1!B2:E5').",
} as const;

const SHEET_ARG_SCHEMA = {
  type: "string",
  description: "Target worksheet name. Defaults to the active worksheet.",
} as const;

const SHEET_INDEX_ARG_SCHEMA = {
  type: "integer",
  description: "Zero-based visible worksheet index. Overrides sheet name when provided.",
} as const;

const RAW_XLSX_AGENT_TOOLS: OfficeAgentToolDefinition[] = [
  {
    name: "read_workbook_summary",
    format: "xlsx",
    readOnly: true,
    description:
      "Return a token-efficient summary of the workbook: sheet list, used dimensions, chart count/list, table list, named ranges, and pivot/slicer presence.",
    parameters: {
      type: "object",
      properties: {
        includeCharts: {
          type: "boolean",
          description: "Include chart metadata entries per sheet (defaults to true).",
        },
        includeTables: {
          type: "boolean",
          description: "Include table metadata entries per sheet (defaults to true).",
        },
        includeNamedRanges: {
          type: "boolean",
          description: "Include workbook defined names (defaults to true).",
        },
      },
      additionalProperties: false,
    },
  },
  {
    name: "read_range",
    format: "xlsx",
    readOnly: true,
    description:
      "Read values, formulas, formatted display text, and number formats for a cell range.",
    parameters: {
      type: "object",
      properties: {
        sheet: SHEET_ARG_SCHEMA,
        sheetIndex: SHEET_INDEX_ARG_SCHEMA,
        range: RANGE_ARG_SCHEMA,
        includeFormulas: {
          type: "boolean",
          description: "Include raw formula strings (defaults to true).",
        },
        includeNumberFormats: {
          type: "boolean",
          description: "Include cell number format strings (defaults to true).",
        },
        maxCells: {
          type: "integer",
          description: "Maximum number of cells to return (defaults to 2000).",
        },
      },
      required: ["range"],
      additionalProperties: false,
    },
  },
  {
    name: "write_cells",
    format: "xlsx",
    readOnly: false,
    description:
      "Write values and/or formulas to specific cells or a 2D range matrix, immediately recalculating dependent formulas in memory.",
    parameters: {
      type: "object",
      properties: {
        sheet: SHEET_ARG_SCHEMA,
        sheetIndex: SHEET_INDEX_ARG_SCHEMA,
        cells: {
          type: "array",
          description: "List of cell writes with { cell: 'A1', value?, formula? }.",
          items: {
            type: "object",
            properties: {
              cell: { type: "string" },
              value: {},
              formula: { type: "string" },
            },
            required: ["cell"],
            additionalProperties: false,
          },
        },
        range: {
          type: "string",
          description: "Top-left or full range when writing a 2D matrix via 'values'.",
        },
        values: {
          type: "array",
          description: "2D array of rows; strings starting with '=' are written as formulas.",
        },
      },
      additionalProperties: false,
    },
  },
  {
    name: "format_range",
    format: "xlsx",
    readOnly: false,
    description:
      "Apply font, color, fill, border, alignment, wrapText, and number format styling to a cell range.",
    parameters: {
      type: "object",
      properties: {
        sheet: SHEET_ARG_SCHEMA,
        sheetIndex: SHEET_INDEX_ARG_SCHEMA,
        range: RANGE_ARG_SCHEMA,
        bold: { type: "boolean" },
        italic: { type: "boolean" },
        underline: {
          type: "string",
          enum: ["none", "single", "double", "singleAccounting", "doubleAccounting"],
        },
        strikethrough: { type: "boolean" },
        fontName: { type: "string" },
        fontSize: { type: "number" },
        fontColor: { type: "string" },
        fillColor: { type: "string" },
        borderColor: { type: "string" },
        borderStyle: {
          type: "string",
          enum: ["none", "thin", "medium", "thick", "dashed", "dotted", "double"],
        },
        borderPreset: {
          type: "string",
          enum: ["all", "outside", "left", "right", "top", "bottom", "none"],
        },
        horizontalAlign: {
          type: "string",
          enum: ["general", "left", "center", "right", "fill", "justify", "centerContinuous", "distributed"],
        },
        verticalAlign: {
          type: "string",
          enum: ["top", "center", "bottom", "justify", "distributed"],
        },
        wrapText: { type: "boolean" },
        numberFormat: { type: "string" },
      },
      required: ["range"],
      additionalProperties: false,
    },
  },
  {
    name: "apply_conditional_heatmap",
    format: "xlsx",
    readOnly: false,
    description:
      "Add a conditional formatting rule (colorScale heatmap, dataBar, or iconSet) to a range.",
    parameters: {
      type: "object",
      properties: {
        sheet: SHEET_ARG_SCHEMA,
        sheetIndex: SHEET_INDEX_ARG_SCHEMA,
        range: RANGE_ARG_SCHEMA,
        kind: {
          type: "string",
          enum: ["colorScale", "dataBar", "iconSet"],
          description: "Rule kind (defaults to 'colorScale').",
        },
        colors: {
          type: "array",
          description: "Optional hex color stops (2-3 for colorScale, 1 for dataBar).",
        },
        iconSet: {
          type: "string",
          description: "Built-in OOXML icon set name (e.g. '3TrafficLights1').",
        },
        showValue: { type: "boolean" },
        reverse: { type: "boolean" },
        thresholds: {
          type: "array",
          description: "Optional threshold stops [{ type: 'min'|'percentile'|'max'|'num', value? }].",
        },
      },
      required: ["range"],
      additionalProperties: false,
    },
  },
  {
    name: "insert_or_update_chart",
    format: "xlsx",
    readOnly: false,
    description:
      "Insert a new chart from a cell range or update an existing chart's type (including modern chartEx types), title, or anchor bounds.",
    parameters: {
      type: "object",
      properties: {
        sheet: SHEET_ARG_SCHEMA,
        sheetIndex: SHEET_INDEX_ARG_SCHEMA,
        chartId: {
          type: "string",
          description: "Existing chart id to update. Omit to insert a new chart.",
        },
        range: {
          type: "string",
          description: "Source data range for inserting a chart.",
        },
        family: {
          type: "string",
          enum: ["bar", "line", "pie"],
          description: "Chart family when inserting a new chart (defaults to 'bar').",
        },
        chartType: {
          type: "string",
          description:
            "Target chart type id when updating an existing chart (supports classic and chartEx types such as ColumnClustered, Line, Pie, Waterfall, Funnel, Treemap, BoxWhisker, Histogram, Sunburst, Pareto).",
        },
        title: { type: "string" },
        hasHeaderRow: { type: "boolean" },
        hasHeaderColumn: { type: "boolean" },
        bounds: {
          type: "object",
          description: "Optional pixel rect { left, top, width, height } to move/resize an existing chart.",
          properties: {
            left: { type: "number" },
            top: { type: "number" },
            width: { type: "number" },
            height: { type: "number" },
          },
          additionalProperties: false,
        },
      },
      additionalProperties: false,
    },
  },
  {
    name: "create_table",
    format: "xlsx",
    readOnly: false,
    description: "Create a structured Excel table (ListObject) over a cell range.",
    parameters: {
      type: "object",
      properties: {
        sheet: SHEET_ARG_SCHEMA,
        sheetIndex: SHEET_INDEX_ARG_SCHEMA,
        range: RANGE_ARG_SCHEMA,
        name: { type: "string" },
        hasHeaders: { type: "boolean" },
        styleName: {
          type: "string",
          description: "Built-in Excel table style name (e.g. 'TableStyleMedium2').",
        },
      },
      required: ["range"],
      additionalProperties: false,
    },
  },
  {
    name: "set_data_validation",
    format: "xlsx",
    readOnly: false,
    description: "Apply or clear a data validation rule on a cell range.",
    parameters: {
      type: "object",
      properties: {
        sheet: SHEET_ARG_SCHEMA,
        sheetIndex: SHEET_INDEX_ARG_SCHEMA,
        range: RANGE_ARG_SCHEMA,
        validationType: {
          type: "string",
          enum: ["list", "whole", "decimal", "date", "textLength", "none"],
        },
        listSource: {
          type: "string",
          description: "Comma-separated list or range formula for 'list' validations.",
        },
        operator: { type: "string" },
        value1: { type: "string" },
        value2: { type: "string" },
        allowBlank: { type: "boolean" },
        showDropdown: { type: "boolean" },
        inputMessage: { type: "string" },
        errorMessage: { type: "string" },
      },
      required: ["range", "validationType"],
      additionalProperties: false,
    },
  },
  {
    name: "set_freeze_panes",
    format: "xlsx",
    readOnly: false,
    description: "Set or clear frozen rows and columns on a worksheet.",
    parameters: {
      type: "object",
      properties: {
        sheet: SHEET_ARG_SCHEMA,
        sheetIndex: SHEET_INDEX_ARG_SCHEMA,
        row: {
          type: "integer",
          description: "Number of top rows to freeze (0 to unfreeze rows).",
        },
        col: {
          type: "integer",
          description: "Number of left columns to freeze (0 to unfreeze columns).",
        },
      },
      additionalProperties: false,
    },
  },
  {
    name: "add_comment",
    format: "xlsx",
    readOnly: false,
    description: "Add, update, or remove a comment on a worksheet cell.",
    parameters: {
      type: "object",
      properties: {
        sheet: SHEET_ARG_SCHEMA,
        sheetIndex: SHEET_INDEX_ARG_SCHEMA,
        cell: {
          type: "string",
          description: "A1 cell reference (e.g. 'B3').",
        },
        text: {
          type: "string",
          description: "Comment text. Pass an empty string to remove an existing comment.",
        },
        author: { type: "string" },
      },
      required: ["cell", "text"],
      additionalProperties: false,
    },
  },
  {
    name: "set_cell_image",
    format: "xlsx",
    readOnly: false,
    description: officeMessagesEn.xlsx.cellImage.toolSetCellImage,
    parameters: {
      type: "object",
      properties: {
        sheet: SHEET_ARG_SCHEMA,
        sheetIndex: SHEET_INDEX_ARG_SCHEMA,
        cell: {
          type: "string",
          description: "A1 cell reference (e.g. 'B3').",
        },
        imageId: {
          type: "string",
          description: "Optional DISPIMG identifier (auto-generated when omitted).",
        },
        dataUrl: {
          type: "string",
          description: "Base64 data URL of the image (e.g. 'data:image/png;base64,...').",
        },
        mimeType: {
          type: "string",
          description: "Image MIME type (defaults to 'image/png').",
        },
        mode: {
          type: "integer",
          enum: [0, 1],
          description: `1 = ${officeMessagesEn.xlsx.cellImage.fitMode}, 0 = ${officeMessagesEn.xlsx.cellImage.stretchMode}.`,
        },
        description: {
          type: "string",
          description: officeMessagesEn.xlsx.cellImage.alt,
        },
      },
      required: ["cell", "dataUrl"],
      additionalProperties: false,
    },
  },
];

export const XLSX_AGENT_TOOLS: readonly OfficeAgentToolDefinition[] = Object.freeze(
  RAW_XLSX_AGENT_TOOLS,
);

const TOOL_BY_NAME = new Map<string, OfficeAgentToolDefinition>(
  XLSX_AGENT_TOOLS.map((tool) => [tool.name, tool]),
);

export function getXlsxAgentToolDefinition(
  name: string,
): OfficeAgentToolDefinition | undefined {
  return TOOL_BY_NAME.get(name);
}

export function isXlsxAgentToolName(name: string): name is XlsxAgentToolName {
  return TOOL_BY_NAME.has(name);
}

function matchesSchemaType(value: unknown, expectedType: string): boolean {
  switch (expectedType) {
    case "string":
      return typeof value === "string";
    case "number":
      return typeof value === "number" && Number.isFinite(value);
    case "integer":
      return typeof value === "number" && Number.isInteger(value);
    case "boolean":
      return typeof value === "boolean";
    case "array":
      return Array.isArray(value);
    case "object":
      return value !== null && typeof value === "object" && !Array.isArray(value);
    case "null":
      return value === null;
    default:
      return true;
  }
}

export function validateXlsxAgentToolCall(
  definitionOrName: OfficeAgentToolDefinition | string,
  call: OfficeAgentToolCall,
): XlsxAgentToolValidationResult {
  const definition =
    typeof definitionOrName === "string"
      ? TOOL_BY_NAME.get(definitionOrName)
      : definitionOrName;
  if (!definition) {
    return {
      valid: false,
      errors: [`Unknown XLSX agent tool: "${String(definitionOrName)}"`],
    };
  }
  if (!call || typeof call !== "object") {
    return { valid: false, errors: ["Tool call must be an object"] };
  }
  if (!call.args || typeof call.args !== "object" || Array.isArray(call.args)) {
    return {
      valid: false,
      errors: [`Tool "${definition.name}" args must be an object`],
    };
  }

  const errors: string[] = [];
  const { properties, required = [], additionalProperties } = definition.parameters;

  for (const key of required) {
    const val = call.args[key];
    if (val === undefined || val === null) {
      errors.push(`Missing required parameter "${key}" for tool "${definition.name}"`);
    }
  }

  if (additionalProperties === false) {
    for (const key of Object.keys(call.args)) {
      if (!Object.prototype.hasOwnProperty.call(properties, key)) {
        errors.push(`Unknown parameter "${key}" for tool "${definition.name}"`);
      }
    }
  }

  for (const [key, schema] of Object.entries(properties)) {
    if (!Object.prototype.hasOwnProperty.call(call.args, key)) continue;
    const value = call.args[key];
    if (value === undefined) continue;
    if (typeof schema.type === "string" && !matchesSchemaType(value, schema.type)) {
      errors.push(
        `Parameter "${key}" for tool "${definition.name}" must be of type "${schema.type}"`,
      );
      continue;
    }
    if (Array.isArray(schema.enum) && !schema.enum.includes(value)) {
      errors.push(
        `Parameter "${key}" for tool "${definition.name}" must be one of: ${schema.enum.map(String).join(", ")}`,
      );
    }
  }

  return { valid: errors.length === 0, errors };
}
