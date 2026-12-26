import "./styles/ofd.css"

export { default as OfdViewer } from "./components/OfdViewer.vue"
export { default as OfdEditor } from "./components/OfdEditor.vue"
export { default as OfdPageCanvas } from "./components/OfdPageCanvas.vue"

export {
  createOfdAgentSession,
  type OfdAgentSessionOptions,
  type OfdEditableSession,
} from "./agent/ofd-agent"
export { useOfdAgentSession } from "./agent/useOfdAgentSession"
export { provideOfdMessages, useOfdLocale, useOfdMessages } from "./i18n"

export {
  parseOfdBytes,
  exportOfdBytes,
  exportOfdAsPdf,
  verifyOfdSeals,
  createOfdDocumentModel,
  type ExportOfdAsPdfOptions,
  type OfdDocument,
  type OfdEditableModel,
  type OfdAnnotation,
  type OfdSealInfo,
  type OfdSealVerificationStatus,
  type OfdSealVerificationInput,
  type OfdSealVerificationResult,
  type OfdSealVerifier,
  type OfdSaveMode,
} from "@arcships/ofd-core"
