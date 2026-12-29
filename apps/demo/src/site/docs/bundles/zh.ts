import { INTRO_AND_FORMAT_DOCS } from "../content/intro-formats"
import { AGENT_UI_API_DOCS } from "../content/agent-ui-api"
import { API_REFERENCE_DOCS } from "../content/api-reference"
import { STANDARDS_AND_BENCHMARKS_DOCS } from "../content/standards-benchmarks"
import type { DocPageDef } from "../types"

export const ALL_DOCS_ZH: DocPageDef[] = [
  ...INTRO_AND_FORMAT_DOCS,
  ...AGENT_UI_API_DOCS,
  ...API_REFERENCE_DOCS,
  ...STANDARDS_AND_BENCHMARKS_DOCS,
]
