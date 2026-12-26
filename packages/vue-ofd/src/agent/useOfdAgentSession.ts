import { computed, onBeforeUnmount, shallowRef } from "vue"
import type { OfficeEditableSessionState } from "@arcships/office-interaction"
import type { OfdDocument, OfdEditableModel } from "@arcships/ofd-core"
import {
  createOfdAgentSession,
  type OfdAgentSessionOptions,
  type OfdEditableSession,
} from "./ofd-agent"

/**
 * Vue 3 composable wrapping `createOfdAgentSession` with reactive session
 * state and automatic cleanup on unmount.
 */
export function useOfdAgentSession(
  input: Uint8Array | OfdDocument | OfdEditableModel,
  options: OfdAgentSessionOptions = {},
) {
  const session: OfdEditableSession = createOfdAgentSession(input, options)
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
    isSigned: computed(() => session.isSigned),
    isDirty: computed(() => state.value.isDirty),
    canUndo: computed(() => state.value.canUndo),
    canRedo: computed(() => state.value.canRedo),
    pendingProposals: computed(() => state.value.pendingProposals),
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
    exportOfdAsPdf: session.exportOfdAsPdf,
  }
}
