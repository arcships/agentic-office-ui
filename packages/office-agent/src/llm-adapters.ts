import type {
  OfficeAgentToolDefinition,
  OfficeAgentToolParameterSchema,
  OfficeAgentTransactionResult,
  OfficeEditApplyMode,
} from "@arcships/office-interaction"
import {
  bytesToBase64,
  MAX_INLINE_TEXT_BASE64_CHARS,
  OfficeAgentError,
  type MediaBlock,
  type MultimodalToolResult,
} from "./protocol"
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

export type OpenAIToolResultContentBlock =
  | { type: "text"; text: string }
  | { type: "image_url"; image_url: { url: string } }
  | { type: "input_audio"; input_audio: { data: string; format: string } }

export interface OpenAIToolResultPayload {
  content: OpenAIToolResultContentBlock[]
}

export type AnthropicToolResultContentBlock =
  | { type: "text"; text: string }
  | { type: "image"; source: { type: "base64"; media_type: string; data: string } }
  | { type: "audio"; source: { type: "base64"; media_type: string; data: string } }

export interface AnthropicToolResultPayload {
  content: AnthropicToolResultContentBlock[]
}

export type GeminiToolResultPart =
  | { text: string }
  | { inlineData: { mimeType: string; data: string } }

export interface GeminiToolResultPayload {
  parts: GeminiToolResultPart[]
}

function resolveAudioFormatFromMime(mimeType: string): string {
  const normalized = mimeType.toLowerCase().split(";")[0]!.trim()
  switch (normalized) {
    case "audio/wav":
    case "audio/x-wav":
    case "audio/wave":
      return "wav"
    case "audio/mpeg":
    case "audio/mp3":
      return "mp3"
    case "audio/ogg":
      return "ogg"
    case "audio/flac":
      return "flac"
    case "audio/mp4":
    case "audio/m4a":
    case "audio/x-m4a":
      return "m4a"
    case "audio/webm":
      return "webm"
    default: {
      const slash = normalized.indexOf("/")
      return slash >= 0 ? normalized.slice(slash + 1).replace(/^x-/u, "") : "wav"
    }
  }
}

function isMediaMimeType(mimeType: string): "image" | "audio" | null {
  const lower = mimeType.toLowerCase().trim()
  if (lower.startsWith("image/")) return "image"
  if (lower.startsWith("audio/")) return "audio"
  return null
}

/**
 * Extracts a normalized native image/audio `MediaBlock` from an Office Agent
 * tool/RPC result (`office/capturePreview`, `office/readMedia`, `office/sampleMedia`),
 * or returns `null` if the result does not carry inline image/audio bytes.
 */
export function extractMediaBlockFromResult(result: unknown): MediaBlock | null {
  if (!result || typeof result !== "object" || Array.isArray(result)) return null
  const record = result as MultimodalToolResult

  // 1. Explicit mediaBlock (e.g. office/readMedia)
  if (record.mediaBlock && typeof record.mediaBlock === "object") {
    const mb = record.mediaBlock as { type?: unknown; data?: unknown; mimeType?: unknown }
    const mimeType = typeof mb.mimeType === "string" ? mb.mimeType.trim() : ""
    const type = mb.type === "image" || mb.type === "audio" ? mb.type : isMediaMimeType(mimeType)
    if (type && mimeType) {
      if (typeof mb.data === "string" && mb.data.length > 0) {
        return { type, data: mb.data, mimeType }
      }
      if (mb.data instanceof Uint8Array && mb.data.byteLength > 0) {
        return { type, data: bytesToBase64(mb.data), mimeType }
      }
    }
  }

  // 2. Raw Uint8Array bytes + image/* or audio/* mimeType (e.g. capturePreview encoding:"bytes")
  if (record.bytes instanceof Uint8Array && typeof record.mimeType === "string") {
    const type = isMediaMimeType(record.mimeType)
    if (type) {
      return {
        type,
        data: bytesToBase64(record.bytes),
        mimeType: record.mimeType.trim(),
      }
    }
  }

  // 3. base64 string + image/* or audio/* mimeType (e.g. capturePreview encoding:"base64")
  if (typeof record.base64 === "string" && record.base64.length > 0 && typeof record.mimeType === "string") {
    const type = isMediaMimeType(record.mimeType)
    if (type) {
      return {
        type,
        data: record.base64,
        mimeType: record.mimeType.trim(),
      }
    }
  }

  return null
}

function looksLikeBase64Blob(value: string): boolean {
  if (value.length <= MAX_INLINE_TEXT_BASE64_CHARS) return false
  const sample = value.slice(0, 256)
  return /^[A-Za-z0-9+/=\r\n]+$/u.test(sample)
}

/**
 * Produces a JSON-safe metadata copy with raw binary bytes and large base64
 * payloads stripped so text/JSON blocks never exceed `maxTextBase64Chars`.
 */
export function stripLargeBase64FromValue(
  value: unknown,
  options: { stripNativeMedia?: boolean; maxTextBase64Chars?: number } = {},
): unknown {
  const maxChars = options.maxTextBase64Chars ?? MAX_INLINE_TEXT_BASE64_CHARS
  const stripNative = options.stripNativeMedia === true
  const seen = new WeakSet<object>()

  function walk(node: unknown, key?: string): unknown {
    if (node === null || node === undefined) return node
    if (typeof node === "string") {
      if (stripNative && (key === "base64" || (key === "data" && node.length > 64))) {
        return `[omitted:${node.length} chars]`
      }
      if (node.length > maxChars && (key === "base64" || key === "data" || looksLikeBase64Blob(node))) {
        return `[omitted:${node.length} chars]`
      }
      return node
    }
    if (typeof node === "number" || typeof node === "boolean") return node
    if (node instanceof Uint8Array) {
      return { omittedBytes: true, byteLength: node.byteLength }
    }
    if (Array.isArray(node)) {
      if (seen.has(node)) return "[circular]"
      seen.add(node)
      return node.map((item) => walk(item))
    }
    if (typeof node === "object") {
      if (seen.has(node)) return "[circular]"
      seen.add(node)
      const out: Record<string, unknown> = {}
      for (const [k, v] of Object.entries(node as Record<string, unknown>)) {
        if (stripNative && k === "base64") continue
        if (stripNative && k === "bytes" && v instanceof Uint8Array) {
          if (!("byteLength" in (node as Record<string, unknown>))) {
            out.byteLength = v.byteLength
          }
          continue
        }
        if (stripNative && k === "mediaBlock" && v && typeof v === "object") {
          const mb = v as { type?: unknown; mimeType?: unknown; data?: unknown }
          const len =
            typeof mb.data === "string"
              ? mb.data.length
              : mb.data instanceof Uint8Array
                ? mb.data.byteLength
                : 0
          out.mediaBlock = {
            ...(mb.type !== undefined ? { type: mb.type } : {}),
            ...(mb.mimeType !== undefined ? { mimeType: mb.mimeType } : {}),
            dataOmitted: true,
            dataLength: len,
          }
          continue
        }
        out[k] = walk(v, k)
      }
      return out
    }
    return String(node)
  }

  return walk(value)
}

/**
 * Adapts an Office Agent multimodal or plain JSON tool result into OpenAI
 * native content blocks (`text` + `image_url` / `input_audio`), stripping any
 * large base64 payload from the JSON text summary.
 */
export function toOpenAIToolResult(result: MultimodalToolResult | unknown): OpenAIToolResultPayload {
  const media = extractMediaBlockFromResult(result)
  const sanitized = stripLargeBase64FromValue(result, { stripNativeMedia: Boolean(media) })
  const summaryJson = JSON.stringify(sanitized ?? null)
  const content: OpenAIToolResultContentBlock[] = [{ type: "text", text: summaryJson }]

  if (media) {
    if (media.type === "image") {
      content.push({
        type: "image_url",
        image_url: { url: `data:${media.mimeType};base64,${media.data}` },
      })
    } else {
      content.push({
        type: "input_audio",
        input_audio: {
          data: media.data,
          format: resolveAudioFormatFromMime(media.mimeType),
        },
      })
    }
  }

  return { content }
}

/**
 * Adapts an Office Agent multimodal or plain JSON tool result into Anthropic
 * native content blocks (`text` + `image` / `audio` with `source.type = "base64"`),
 * stripping any large base64 payload from the JSON text summary.
 */
export function toAnthropicToolResult(result: MultimodalToolResult | unknown): AnthropicToolResultPayload {
  const media = extractMediaBlockFromResult(result)
  const sanitized = stripLargeBase64FromValue(result, { stripNativeMedia: Boolean(media) })
  const summaryJson = JSON.stringify(sanitized ?? null)
  const content: AnthropicToolResultContentBlock[] = [{ type: "text", text: summaryJson }]

  if (media) {
    content.push({
      type: media.type,
      source: {
        type: "base64",
        media_type: media.mimeType,
        data: media.data,
      },
    })
  }

  return { content }
}

/**
 * Adapts an Office Agent multimodal or plain JSON tool result into Gemini
 * native `parts` (`{ text }` + `{ inlineData: { mimeType, data } }`),
 * stripping any large base64 payload from the JSON text summary.
 */
export function toGeminiToolResult(result: MultimodalToolResult | unknown): GeminiToolResultPayload {
  const media = extractMediaBlockFromResult(result)
  const sanitized = stripLargeBase64FromValue(result, { stripNativeMedia: Boolean(media) })
  const summaryJson = JSON.stringify(sanitized ?? null)
  const parts: GeminiToolResultPart[] = [{ text: summaryJson }]

  if (media) {
    parts.push({
      inlineData: {
        mimeType: media.mimeType,
        data: media.data,
      },
    })
  }

  return { parts }
}
