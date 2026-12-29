import type { OfficeAgentToolDefinition } from "@arcships/office-interaction"
import { OFFICE_AGENT_RPC_METHODS, type OfficeSessionSummary } from "./protocol"
import type { OfficeAgentRuntime } from "./runtime"

export interface DescribeOptions {
  sessionId?: string
  compact?: boolean
}

export interface CompactToolDescriptor {
  name: string
  format: string
  readOnly: boolean
  args: string[]
  desc: string
}

export interface OfficeAgentDescription {
  name: string
  version: string
  compact: boolean
  supportedFormats: readonly string[]
  rpcMethods: readonly string[]
  verbs: readonly string[]
  selectors: Readonly<Record<string, readonly string[]>>
  sessions: OfficeSessionSummary[]
  tools: CompactToolDescriptor[] | OfficeAgentToolDefinition[]
}

const SUPPORTED_FORMATS = Object.freeze(["docx", "xlsx", "pptx", "ofd", "pdf"])
const L2_VERBS = Object.freeze(["add", "set", "remove", "move", "swap", "findReplace"])
const SELECTOR_GRAMMAR = Object.freeze({
  docx: ["/body/p[N]", "/body/tbl[N]", "p:contains(text)", "heading", "table", "comment"],
  xlsx: ["Sheet!A1:B5", "Sheet!A1", "/sheet[N]", "sheet:Name"],
  pptx: ["slide[N]", "slide[N] shape", "slide[N] table", "slide[N] notes", "shape:contains(text)"],
  ofd: ["/page[N]", "page[N] text", "seal", "annotation"],
  pdf: ["/page[N]", "page[N] text", "seal", "annotation"],
})

function compactTool(tool: OfficeAgentToolDefinition): CompactToolDescriptor {
  const props = tool.parameters?.properties ? Object.keys(tool.parameters.properties) : []
  const shortDesc = tool.description.length > 72 ? `${tool.description.slice(0, 69)}...` : tool.description
  return {
    name: tool.name,
    format: tool.format,
    readOnly: Boolean(tool.readOnly),
    args: props,
    desc: shortDesc,
  }
}

export function describeOfficeAgent(
  runtime: OfficeAgentRuntime,
  options: DescribeOptions = {},
): OfficeAgentDescription {
  const compact = Boolean(options.compact)
  const sessions = options.sessionId
    ? [runtime.requireSession(options.sessionId).getSummary()]
    : runtime.listSessions()

  const rawTools: OfficeAgentToolDefinition[] = []
  if (options.sessionId) {
    rawTools.push(...runtime.requireSession(options.sessionId).getAgentTools())
  } else {
    for (const s of sessions) {
      const sess = runtime.getSession(s.sessionId)
      if (sess) rawTools.push(...sess.getAgentTools())
    }
  }

  return {
    name: "@arcships/office-agent",
    version: "0.10.0",
    compact,
    supportedFormats: SUPPORTED_FORMATS,
    rpcMethods: OFFICE_AGENT_RPC_METHODS,
    verbs: L2_VERBS,
    selectors: SELECTOR_GRAMMAR,
    sessions,
    tools: compact ? rawTools.map(compactTool) : rawTools,
  }
}
