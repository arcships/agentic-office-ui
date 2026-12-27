/**
 * `@arcships/pptx-core/editor`
 *
 * Pure-TypeScript PPTX editing, generation, zero-eval safe layout scripting,
 * typography/geometry layout auditing, agent tool execution, and dirty-slide
 * byte-preserving `.pptx` export engine.
 */

export * from "./model"
export * from "./factory"
export * from "./parser"
export * from "./journal"
export * from "./script-sandbox"
export * from "./layout-audit"
export * from "./exporter"
export * from "./extract"
export * from "./agent-tools"
export {
  createPptxAgentSession,
  type HeadlessPptxAgentSession,
  type PptxHeadlessSessionOptions,
  type PptxHeadlessSessionSource,
} from "./session"
export {
  loadPptxPresentation,
  type LoadPptxPresentationOptions,
  type LoadedPptxPresentation,
} from "../load-presentation"
