import type {
  OfficeAgentToolDefinition,
  OfficeAgentToolParameterSchema,
  OfficeAgentTransactionResult,
  OfficeEditApplyMode,
} from "@arcships/office-interaction"
import { OfficeAgentError } from "./protocol"
import type { OfficeAgentRuntime } from "./runtime"

export interface LlmToolAdapterOptions {
  namespace?: string
  separator?: string
  strict?: boolean
  compact?: boolean
}

export interface OpenAIToolDefinition {
  type: "function"
  function: {
    name: string
    description: string
    parameters: OfficeAgentToolParameterSchema
    strict?: boolean
  }
}

export interface AnthropicToolDefinition {
  name: string
  description: string
  input_schema: OfficeAgentToolParameterSchema
}

export interface GeminiFunctionDeclaration {
  name: string
  description: string
  parameters: OfficeAgentToolParameterSchema
}

export interface GeminiToolsPayload {
  functionDeclarations: GeminiFunctionDeclaration[]
}

export interface DispatchLlmToolCallInput {
  id?: string
  sessionId?: string
  name: string
  arguments: Readonly<Record<string, unknown>> | string
  mode?: OfficeEditApplyMode
  author?: string
  expectedRevision?: string
  separator?: string
}

const DEFAULT_SEPARATOR = "__"

export function formatNamespacedToolName(
  toolName: string,
  namespace?: string,
  separator = DEFAULT_SEPARATOR,
): string {
  if (!namespace) return toolName
  return `${namespace}${separator}${toolName}`
}

export function parseNamespacedToolName(
  name: string,
  separator = DEFAULT_SEPARATOR,
): { sessionId?: string; tool: string } {
  const index = name.indexOf(separator)
  if (index <= 0 || index + separator.length >= name.length) {
    return { tool: name }
  }
  return {
    sessionId: name.slice(0, index),
    tool: name.slice(index + separator.length),
  }
}

function compactDescription(desc: string, compact?: boolean): string {
  if (!compact) return desc
  const firstSentence = desc.split(/(?<=\.)\s+/u)[0] ?? desc
  return firstSentence.length > 72 ? `${firstSentence.slice(0, 69)}...` : firstSentence
}

function compactParameters(
  params: OfficeAgentToolParameterSchema,
  compact?: boolean,
): OfficeAgentToolParameterSchema {
  if (!compact) return params
  const properties: Record<string, Record<string, unknown>> = {}
  for (const [key, prop] of Object.entries(params.properties ?? {})) {
    const entry: Record<string, unknown> = {}
    if ("type" in prop) entry.type = (prop as Record<string, unknown>).type
    if ("enum" in prop) entry.enum = (prop as Record<string, unknown>).enum
    if ("items" in prop) entry.items = (prop as Record<string, unknown>).items
    properties[key] = entry
  }
  return {
    type: "object",
    properties,
    ...(params.required ? { required: params.required } : {}),
  }
}

export function toOpenAITools(
  tools: readonly OfficeAgentToolDefinition[],
  options: LlmToolAdapterOptions = {},
): OpenAIToolDefinition[] {
  const separator = options.separator ?? DEFAULT_SEPARATOR
  return tools.map((tool) => ({
    type: "function",
    function: {
      name: formatNamespacedToolName(tool.name, options.namespace, separator),
      description: compactDescription(tool.description, options.compact),
      parameters: compactParameters(tool.parameters, options.compact),
      ...(options.strict !== undefined ? { strict: options.strict } : {}),
    },
  }))
}

export function toAnthropicTools(
  tools: readonly OfficeAgentToolDefinition[],
  options: LlmToolAdapterOptions = {},
): AnthropicToolDefinition[] {
  const separator = options.separator ?? DEFAULT_SEPARATOR
  return tools.map((tool) => ({
    name: formatNamespacedToolName(tool.name, options.namespace, separator),
    description: compactDescription(tool.description, options.compact),
    input_schema: compactParameters(tool.parameters, options.compact),
  }))
}

export function toGeminiTools(
  tools: readonly OfficeAgentToolDefinition[],
  options: LlmToolAdapterOptions = {},
): GeminiToolsPayload {
  const separator = options.separator ?? DEFAULT_SEPARATOR
  return {
    functionDeclarations: tools.map((tool) => ({
      name: formatNamespacedToolName(tool.name, options.namespace, separator),
      description: compactDescription(tool.description, options.compact),
      parameters: compactParameters(tool.parameters, options.compact),
    })),
  }
}

function parseArguments(input: Readonly<Record<string, unknown>> | string): Readonly<Record<string, unknown>> {
  if (typeof input === "string") {
    const trimmed = input.trim()
    if (!trimmed) return {}
    let parsed: unknown
    try {
      parsed = JSON.parse(trimmed)
    } catch (error) {
      throw new OfficeAgentError("INVALID_PARAMS", "LLM tool call arguments must be valid JSON.", {
        cause: error,
      })
    }
    if (!parsed || typeof parsed !== "object" || Array.isArray(parsed)) {
      throw new OfficeAgentError("INVALID_PARAMS", "LLM tool call arguments JSON must decode to an object.")
    }
    return parsed as Readonly<Record<string, unknown>>
  }
  if (!input || typeof input !== "object" || Array.isArray(input)) {
    throw new OfficeAgentError("INVALID_PARAMS", "LLM tool call arguments must be an object.")
  }
  return input
}

export async function dispatchLlmToolCall(
  runtime: OfficeAgentRuntime,
  input: DispatchLlmToolCallInput,
): Promise<OfficeAgentTransactionResult> {
  const separator = input.separator ?? DEFAULT_SEPARATOR
  const args = parseArguments(input.arguments)

  let sessionId = input.sessionId?.trim() || undefined
  let toolName = input.name.trim()

  if (!toolName) {
    throw new OfficeAgentError("INVALID_PARAMS", "LLM tool call name must be a non-empty string.")
  }

  if (!sessionId) {
    const parsed = parseNamespacedToolName(toolName, separator)
    if (parsed.sessionId && runtime.getSession(parsed.sessionId)) {
      sessionId = parsed.sessionId
      toolName = parsed.tool
    } else {
      const sessions = runtime.listSessions()
      if (sessions.length === 1) {
        sessionId = sessions[0]!.sessionId
        if (parsed.sessionId === sessionId) {
          toolName = parsed.tool
        }
      } else {
        const matches = sessions.filter((summary) =>
          runtime.getSession(summary.sessionId)?.getAgentTools().some((t) => t.name === toolName),
        )
        if (matches.length === 1) {
          sessionId = matches[0]!.sessionId
        } else {
          throw new OfficeAgentError(
            "SESSION_NOT_FOUND",
            `Cannot resolve target session for tool "${input.name}". Provide sessionId or use "<sessionId>${separator}<tool>" naming.`,
          )
        }
      }
    }
  } else {
    const prefix = `${sessionId}${separator}`
    if (toolName.startsWith(prefix)) {
      toolName = toolName.slice(prefix.length)
    }
  }

  const session = runtime.requireSession(sessionId)
  return session.callTool(toolName, args, {
    id: input.id,
    mode: input.mode,
    author: input.author,
    expectedRevision: input.expectedRevision,
  })
}
