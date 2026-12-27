import { shallowRef, type ShallowRef } from "vue";
import {
  createXlsxAgentSessionFromDriver,
  type OfficeEditableSession,
  type OfficeEditProposal,
  type OfficeSaveLocalOptions,
  type OfficeSaveLocalResult,
  type XlsxAgentDriver,
  type XlsxDriverSessionOptions,
  type XlsxViewerController,
} from "@arcships/xlsx-core";
import { saveBytesToLocal } from "@arcships/office-interaction";
import { getXlsxControllerAgentHooks } from "./agent-internal";

const XLSX_MIME_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
const DEFAULT_SAVE_FILE_NAME = "workbook.xlsx";

function ensureXlsxFileName(fileName: string | undefined): string {
  const trimmed = fileName?.trim();
  if (!trimmed) return DEFAULT_SAVE_FILE_NAME;
  return /\.[a-z0-9]+$/i.test(trimmed) ? trimmed : `${trimmed}.xlsx`;
}

/**
 * Save `.xlsx` bytes locally via the shared `@arcships/office-interaction`
 * `saveBytesToLocal` pipeline with `.xlsx` filename and MIME defaults.
 */
export async function saveXlsxBytesToLocal(
  bytes: Uint8Array,
  options: OfficeSaveLocalOptions = {},
): Promise<OfficeSaveLocalResult> {
  return saveBytesToLocal(bytes, {
    ...options,
    fileName: ensureXlsxFileName(options.fileName),
    mimeType: options.mimeType?.trim() || XLSX_MIME_TYPE,
  });
}

export interface UseXlsxAgentSessionOptions extends XlsxDriverSessionOptions {}

export interface XlsxAgentSession extends OfficeEditableSession<"xlsx"> {
  /** Reactive list of pending proposals (convenience for Vue overlays). */
  readonly pendingProposals: ShallowRef<readonly OfficeEditProposal[]>;
  /** All tracked proposals in chronological order. */
  getProposals(): readonly OfficeEditProposal[];
  /** Clear accepted/rejected proposal history (keeps pending proposals). */
  clearResolvedProposals(): void;
}

export function useXlsxAgentSession(
  controller: XlsxViewerController,
  options: UseXlsxAgentSessionOptions = {},
): XlsxAgentSession {
  const pendingProposalsRef = shallowRef<readonly OfficeEditProposal[]>([]);

  function getHooks() {
    return getXlsxControllerAgentHooks(controller);
  }

  const driver: XlsxAgentDriver = {
    getWorkbook() {
      return getHooks()?.getWorkbook() ?? controller.workbook ?? null;
    },
    getImageAssets() {
      return getHooks()?.getImageAssets() ?? null;
    },
    getChartAssets() {
      return getHooks()?.getChartAssets() ?? null;
    },
    getSheets() {
      return controller.sheets ?? [];
    },
    getActiveSheetIndex() {
      return controller.activeSheetIndex ?? 0;
    },
    getActiveSheet() {
      return controller.activeSheet ?? controller.sheets?.[controller.activeSheetIndex ?? 0] ?? null;
    },
    setActiveSheetIndex(index) {
      if (typeof controller.setActiveSheetIndex === "function") {
        controller.setActiveSheetIndex(index);
      }
    },
    getRevision() {
      return controller.revision ?? 0;
    },
    getDocumentId() {
      return options.documentId
        ?? getHooks()?.getDocumentId()
        ?? controller.displayFileName
        ?? "xlsx-document";
    },
    getFileName() {
      return controller.displayFileName;
    },
    getSourceFormat() {
      return controller.sourceFormat;
    },
    getDefaultExportFormat() {
      return controller.defaultExportFormat ?? "xlsx";
    },
    isConvertedFromLegacy() {
      return controller.isConvertedFromLegacy ?? false;
    },
    getSheetByIndex(sheetIndex) {
      return getHooks()?.getSheetByIndex(sheetIndex) ?? controller.sheets?.[sheetIndex] ?? null;
    },
    bumpRevision() {
      getHooks()?.bumpRevision();
    },
    getSheetCharts(sheetIndex) {
      return typeof controller.getSheetCharts === "function"
        ? controller.getSheetCharts(sheetIndex)
        : [];
    },
    getChartById(chartId) {
      return typeof controller.getChartById === "function"
        ? controller.getChartById(chartId)
        : null;
    },
    getSelectedChartId() {
      return controller.selectedChartId ?? null;
    },
    getTables() {
      return controller.tables ?? [];
    },
    getDefinedNames() {
      return controller.definedNames ?? [];
    },
    createSavedWorkbookBytes(reportSanitizationWarning = false) {
      const hooks = getHooks();
      if (hooks) {
        return hooks.createSavedWorkbookBytes(reportSanitizationWarning);
      }
      const workbook = controller.workbook;
      if (workbook && typeof workbook.saveXlsxBytes === "function") {
        return workbook.saveXlsxBytes();
      }
      throw new Error("No workbook bytes are available to export.");
    },
    recalculateInPlace() {
      const hooks = getHooks();
      if (hooks) {
        return hooks.recalculateInPlace();
      }
      controller.recalculate();
      return { calculated: true, safeToRefresh: true, skipReason: null };
    },
    refreshWorkbookState() {
      getHooks()?.refreshWorkbookState();
    },
    restoreWorkbookFromBytes(bytes, restoreOptions) {
      const hooks = getHooks();
      if (!hooks) return false;
      return hooks.restoreWorkbookFromBytes(bytes, restoreOptions);
    },
    addConditionalFormatRule(draft) {
      return controller.addConditionalFormatRule(draft);
    },
    insertChart(input) {
      return controller.insertChart(input);
    },
    updateChart(chartId, patch) {
      controller.updateChart(chartId, patch);
      return true;
    },
    changeChartType(chartId, chartTypeId) {
      return controller.changeChartType(chartId, chartTypeId);
    },
    setChartRect(chartId, rect) {
      if (typeof controller.setChartRect === "function") {
        controller.setChartRect(chartId, rect);
        return true;
      }
      return false;
    },
    createTable(input) {
      return controller.createTable(input);
    },
    setDataValidation(range, input) {
      if (input === null) {
        controller.selectRange(range);
        return controller.setSelectionDataValidation(null);
      }
      return controller.setSelectionDataValidation(input);
    },
    setFreezePanes(freeze) {
      return controller.setFreezePanes(freeze);
    },
    setCellComment(cell, input) {
      return controller.setCellComment(cell, input);
    },
    canControllerUndo() {
      return controller.canUndo === true;
    },
    canControllerRedo() {
      return controller.canRedo === true;
    },
    controllerUndo() {
      controller.undo();
    },
    controllerRedo() {
      controller.redo();
    },
  };

  const session = createXlsxAgentSessionFromDriver(driver, options);
  pendingProposalsRef.value = session.getState().pendingProposals;
  session.subscribe((state) => {
    pendingProposalsRef.value = state.pendingProposals;
  });

  return {
    format: "xlsx",
    get sourceFormat() { return session.sourceFormat; },
    defaultExportFormat: "xlsx",
    get isConvertedFromLegacy() { return session.isConvertedFromLegacy; },
    pendingProposals: pendingProposalsRef,
    getState: () => session.getState(),
    subscribe: (listener) => session.subscribe(listener),
    getAgentTools: () => session.getAgentTools(),
    applyAgentTransaction: (txn, txnOptions) => session.applyAgentTransaction(txn, txnOptions),
    acceptProposal: (proposalId) => session.acceptProposal(proposalId),
    rejectProposal: (proposalId) => session.rejectProposal(proposalId),
    acceptAllProposals: (batchId) => session.acceptAllProposals(batchId),
    rejectAllProposals: (batchId) => session.rejectAllProposals(batchId),
    undo: () => session.undo(),
    redo: () => session.redo(),
    toBytes: (exportOptions) => session.toBytes(exportOptions),
    saveToLocal: (saveOptions) => session.saveToLocal(saveOptions),
    getProposals: () => session.getProposals(),
    clearResolvedProposals: () => session.clearResolvedProposals(),
    getDocumentRevision: () => session.getDocumentRevision(),
    dispose: () => session.dispose(),
  };
}
