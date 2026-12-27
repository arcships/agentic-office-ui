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
  {
    name: "manage_sheets",
    format: "xlsx",
    readOnly: false,
    description:
      "Add, remove, rename, reorder, or change visibility of worksheets in the workbook.",
    parameters: {
      type: "object",
      properties: {
        op: {
          type: "string",
          enum: ["add", "remove", "rename", "reorder", "set_visibility"],
          description: "Sheet management operation to perform.",
        },
        name: {
          type: "string",
          description: "Target worksheet name (or new sheet name when op='add').",
        },
        newName: {
          type: "string",
          description: "New worksheet name when op='rename'.",
        },
        sheetIndex: SHEET_INDEX_ARG_SCHEMA,
        toIndex: {
          type: "integer",
          description: "Zero-based destination slot index when op='reorder'.",
        },
        visibility: {
          type: "string",
          enum: ["visible", "hidden", "veryHidden"],
          description: "Target visibility state when op='set_visibility'.",
        },
      },
      required: ["op"],
      additionalProperties: false,
    },
  },
  {
    name: "insert_delete_rows_cols",
    format: "xlsx",
    readOnly: false,
    description:
      "Insert or delete rows or columns on a worksheet, shifting cells, authored objects, and cross-sheet formula references (expanding adjacent range ends like SUM(B2:B4) -> SUM(B2:B5) on insert).",
    parameters: {
      type: "object",
      properties: {
        sheet: SHEET_ARG_SCHEMA,
        sheetIndex: SHEET_INDEX_ARG_SCHEMA,
        axis: {
          type: "string",
          enum: ["row", "col"],
          description: "Axis to modify ('row' or 'col').",
        },
        op: {
          type: "string",
          enum: ["insert", "delete"],
          description: "Whether to insert or delete.",
        },
        index: {
          type: "integer",
          description: "Zero-based first affected row or column index.",
        },
        count: {
          type: "integer",
          description: "Number of rows or columns to insert or delete (defaults to 1).",
        },
      },
      required: ["axis", "op", "index"],
      additionalProperties: false,
    },
  },
  {
    name: "merge_cells",
    format: "xlsx",
    readOnly: false,
    description: "Merge or unmerge a rectangular cell range on a worksheet.",
    parameters: {
      type: "object",
      properties: {
        sheet: SHEET_ARG_SCHEMA,
        sheetIndex: SHEET_INDEX_ARG_SCHEMA,
        range: RANGE_ARG_SCHEMA,
        unmerge: {
          type: "boolean",
          description: "Set true to unmerge the range instead of merging (defaults to false).",
        },
      },
      required: ["range"],
      additionalProperties: false,
    },
  },
  {
    name: "set_named_range",
    format: "xlsx",
    readOnly: false,
    description: "Create, update, or remove a workbook or sheet-scoped defined name (named range).",
    parameters: {
      type: "object",
      properties: {
        name: {
          type: "string",
          description: "Defined name identifier (e.g. 'BaseTotal').",
        },
        ref: {
          type: "string",
          description: "Formula reference string (e.g. 'Summary!$B$2'). Required unless remove=true.",
        },
        remove: {
          type: "boolean",
          description: "Set true to delete the defined name (defaults to false).",
        },
        localSheetId: {
          type: "integer",
          description: "Optional zero-based worksheet index for a sheet-scoped defined name.",
        },
      },
      required: ["name"],
      additionalProperties: false,
    },
  },
  {
    name: "manage_pivot_table",
    format: "xlsx",
    readOnly: false,
    description: "List, refresh all, create, or delete pivot tables in the workbook.",
    parameters: {
      type: "object",
      properties: {
        op: {
          type: "string",
          enum: ["list", "refresh_all", "create", "delete"],
          description: "Pivot table operation to perform.",
        },
        sheet: SHEET_ARG_SCHEMA,
        sheetIndex: SHEET_INDEX_ARG_SCHEMA,
        sourceRange: {
          type: "string",
          description: "Source data range (e.g. 'Data!A1:D20') when op='create'.",
        },
        destCell: {
          type: "string",
          description: "Destination top-left cell (e.g. 'F1') when op='create'.",
        },
        name: {
          type: "string",
          description: "Pivot table name or id (for 'create' or 'delete').",
        },
      },
      required: ["op"],
      additionalProperties: false,
    },
  },
  {
    name: "set_hyperlink",
    format: "xlsx",
    readOnly: false,
    description: "Create, update, or remove an external or internal ('#Sheet!A1') hyperlink on a cell.",
    parameters: {
      type: "object",
      properties: {
        sheet: SHEET_ARG_SCHEMA,
        sheetIndex: SHEET_INDEX_ARG_SCHEMA,
        cell: {
          type: "string",
          description: "A1 cell reference (e.g. 'A1').",
        },
        target: {
          type: "string",
          description: "URL or '#Sheet!A1' internal target. Pass an empty string to remove.",
        },
        tooltip: {
          type: "string",
          description: "Optional screen-tip text shown on hover.",
        },
      },
      required: ["cell", "target"],
      additionalProperties: false,
    },
  },
  {
    name: "set_auto_filter",
    format: "xlsx",
    readOnly: false,
    description: "Apply or clear a worksheet AutoFilter range.",
    parameters: {
      type: "object",
      properties: {
        sheet: SHEET_ARG_SCHEMA,
        sheetIndex: SHEET_INDEX_ARG_SCHEMA,
        range: {
          type: "string",
          description: "A1 range to filter (e.g. 'A1:D20'). Omit when clear=true.",
        },
        clear: {
          type: "boolean",
          description: "Set true to clear the worksheet AutoFilter.",
        },
      },
      additionalProperties: false,
    },
  },
  {
    name: "set_column_row_size",
    format: "xlsx",
    readOnly: false,
    description: "Set row height (points) or column width (characters) and/or hidden flag on a worksheet row or column.",
    parameters: {
      type: "object",
      properties: {
        sheet: SHEET_ARG_SCHEMA,
        sheetIndex: SHEET_INDEX_ARG_SCHEMA,
        axis: {
          type: "string",
          enum: ["row", "col"],
          description: "Axis to resize or hide ('row' or 'col').",
        },
        index: {
          type: "integer",
          description: "Zero-based row or column index.",
        },
        size: {
          type: "number",
          description: "Row height in points or column width in Excel character units.",
        },
        hidden: {
          type: "boolean",
          description: "Whether to hide (true) or unhide (false) the row or column.",
        },
      },
      required: ["axis", "index"],
      additionalProperties: false,
    },
  },
  {
    name: "set_sheet_protection",
    format: "xlsx",
    readOnly: false,
    description: "Enable or disable worksheet protection with optional password and selection flags.",
    parameters: {
      type: "object",
      properties: {
        sheet: SHEET_ARG_SCHEMA,
        sheetIndex: SHEET_INDEX_ARG_SCHEMA,
        protected: {
          type: "boolean",
          description: "True to protect the worksheet, false to unprotect it.",
        },
        password: {
          type: "string",
          description: "Optional protection password.",
        },
        allowSelectLockedCells: {
          type: "boolean",
        },
        allowSelectUnlockedCells: {
          type: "boolean",
        },
      },
      required: ["protected"],
      additionalProperties: false,
    },
  },
  {
    name: "set_page_setup",
    format: "xlsx",
    readOnly: false,
    description: "Configure worksheet page orientation, paper size, scaling/fit-to-page, margins, and print areas.",
    parameters: {
      type: "object",
      properties: {
        sheet: SHEET_ARG_SCHEMA,
        sheetIndex: SHEET_INDEX_ARG_SCHEMA,
        orientation: {
          type: "string",
          enum: ["portrait", "landscape"],
        },
        paperSize: {
          type: "integer",
          description: "OOXML paper size code (e.g. 1=Letter, 9=A4).",
        },
        fitToPage: { type: "boolean" },
        fitToWidth: { type: "integer" },
        fitToHeight: { type: "integer" },
        scale: { type: "integer" },
        pageMargins: {
          type: "object",
          description: "Margins in inches: { left?, right?, top?, bottom?, header?, footer? }.",
        },
        printAreas: {
          type: "array",
          description: "List of A1 ranges (e.g. ['A1:D20']) or cell range objects. Empty array clears print areas.",
        },
      },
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
