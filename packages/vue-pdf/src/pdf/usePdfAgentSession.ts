import { computed, onBeforeUnmount, shallowRef } from "vue"
import {
  createPdfAgentSession,
  type OfficeEditableSessionState,
  type PdfAgentSessionHost,
  type PdfAgentSessionOptions,
  type PdfEditableSession,
} from "./pdf-agent"

/**
 * Vue 3 composable wrapping `createPdfAgentSession` with reactive session
 * state and automatic cleanup on unmount.
 */
export function usePdfAgentSession(
  host: PdfAgentSessionHost,
  options: PdfAgentSessionOptions = {},
) {
  const session: PdfEditableSession = createPdfAgentSession(host, options)
  const state = shallowRef<OfficeEditableSessionState>(session.getState())
  const unsubscribe = session.subscribe((next) => {
    state.value = next
  })

  onBeforeUnmount(() => {
    unsubscribe()
    session.dispose()
  })

  return {
    session,
    state,
    isDirty: computed(() => state.value.isDirty),
    canUndo: computed(() => state.value.canUndo),
    canRedo: computed(() => state.value.canRedo),
    pendingProposals: computed(() => state.value.pendingProposals),
    sourceFormat: computed(() => state.value.sourceFormat ?? "pdf"),
    defaultExportFormat: computed(() => state.value.defaultExportFormat ?? "pdf"),
    isConvertedFromLegacy: computed(() => state.value.isConvertedFromLegacy ?? false),
    getAgentTools: () => session.getAgentTools(),
    applyAgentTransaction: session.applyAgentTransaction,
    acceptProposal: session.acceptProposal,
    rejectProposal: session.rejectProposal,
    acceptAllProposals: session.acceptAllProposals,
    rejectAllProposals: session.rejectAllProposals,
    undo: session.undo,
    redo: session.redo,
    toBytes: session.toBytes,
    saveToLocal: session.saveToLocal,
    saveDocument: session.saveDocument,
    recordMutation: session.recordMutation,
    waitForIdle: session.waitForIdle,
  }
}
