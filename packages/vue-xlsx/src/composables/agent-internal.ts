import type { Workbook, XlsxCellStyleInput, XlsxSheetData } from "@arcships/xlsx-core";
import type { WorkbookChartAssets, WorkbookImageAssets } from "@arcships/xlsx-core";

export interface XlsxAgentCellMutationSnapshot {
  row: number;
  col: number;
  a1: string;
  formula: string | null;
  value: unknown;
  style: XlsxCellStyleInput | Record<string, unknown> | null;
}

export interface XlsxAgentRecalculateResult {
  calculated: boolean;
  safeToRefresh: boolean;
  skipReason?: string | null;
}

export interface XlsxControllerAgentHooks {
  createSavedWorkbookBytes: (reportSanitizationWarning?: boolean) => Uint8Array;
  getWorkbook: () => Workbook | null;
  getImageAssets: () => WorkbookImageAssets | null;
  getChartAssets: () => WorkbookChartAssets | null;
  recalculateInPlace: () => XlsxAgentRecalculateResult;
  refreshWorkbookState: () => void;
  restoreWorkbookFromBytes: (bytes: Uint8Array, options?: { activeSheetIndex?: number }) => boolean;
  getSheetByIndex: (sheetIndex: number) => XlsxSheetData | null;
  bumpRevision: () => void;
  getDocumentId: () => string;
}

const agentHooksRegistry = new WeakMap<object, XlsxControllerAgentHooks>();

export function registerXlsxControllerAgentHooks(
  controller: object,
  hooks: XlsxControllerAgentHooks,
): void {
  agentHooksRegistry.set(controller, hooks);
}

export function getXlsxControllerAgentHooks(
  controller: object | null | undefined,
): XlsxControllerAgentHooks | null {
  if (!controller || typeof controller !== "object") {
    return null;
  }
  return agentHooksRegistry.get(controller) ?? null;
}
