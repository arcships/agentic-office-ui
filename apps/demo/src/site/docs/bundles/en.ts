import { INTRO_AND_FORMAT_DOCS_EN } from "../content/en/intro-formats"
import { AGENT_UI_API_DOCS_EN } from "../content/en/agent-ui-api"
import { API_REFERENCE_DOCS_EN } from "../content/en/api-reference"
import { STANDARDS_AND_BENCHMARKS_DOCS_EN } from "../content/en/standards-benchmarks"
import type { DocPageDef } from "../types"

export const ALL_DOCS_EN: DocPageDef[] = [
  ...INTRO_AND_FORMAT_DOCS_EN,
  ...AGENT_UI_API_DOCS_EN,
  ...API_REFERENCE_DOCS_EN,
  ...STANDARDS_AND_BENCHMARKS_DOCS_EN,
]
