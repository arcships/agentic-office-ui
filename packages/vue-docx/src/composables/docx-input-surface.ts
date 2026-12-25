// Which input surface the editor renders for body paragraphs.
//
// The reference composer renders body text statically and edits it through one
// overlay textarea (analysis/docx/textarea-architecture.md). The editor route
// provides `"mirror"`; the viewer never does, and table cells keep their own
// contenteditable paragraphs.
import type { InjectionKey } from "vue"

export type DocxInputSurface = "contenteditable" | "mirror" | "cursor-agent"

export const DOCX_INPUT_SURFACE_KEY: InjectionKey<DocxInputSurface> = Symbol(
  "docx-input-surface"
)
