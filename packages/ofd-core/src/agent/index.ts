import {
  createOfficeProposalStore,
  createOfficeTransactionId,
  saveBytesToLocal,
  validateOfficeAgentToolCall,
  type OfficeAgentErrorCode,
  type OfficeAgentToolCall,
  type OfficeAgentToolCallResult,
  type OfficeAgentToolDefinition,
  type OfficeAgentTransactionInput,
  type OfficeAgentTransactionResult,
  type OfficeDocumentRevision,
  type OfficeEditableSession,
  type OfficeEditableSessionState,
  type OfficeEditApplyMode,
  type OfficeEditProposal,
  type OfficeExportBytesOptions,
  type OfficeSaveLocalOptions,
  type OfficeSaveLocalResult,
} from "@arcships/office-interaction"
import { createOfdDocumentModel, type OfdEditableModel } from "../model"
import { verifyOfdSeals } from "../seal-verify"
import {
  createOfdDocument,
  type CreateOfdDocumentSpec,
  type CreateOfdPageSpec,
  type CreateOfdTextSpec,
} from "../create-ofd"
import type {
  OfdAnnotation,
  OfdDocument,
  OfdRectMm,
  OfdSaveMode,
} from "../types"

export {
  createOfdDocument,
  type CreateOfdDocumentSpec,
  type CreateOfdPageSpec,
  type CreateOfdTextSpec,
}

export type {
  OfficeAgentErrorCode,
  OfficeAgentToolCall,
  OfficeAgentToolCallResult,
  OfficeAgentToolDefinition,
  OfficeAgentTransactionInput,
  OfficeAgentTransactionResult,
  OfficeDocumentRevision,
  OfficeEditableSession,
  OfficeEditableSessionState,
  OfficeEditApplyMode,
  OfficeEditProposal,
  OfficeExportBytesOptions,
  OfficeSaveLocalOptions,
  OfficeSaveLocalResult,
}

export type OfdAgentSessionSource =
  | Uint8Array
  | ArrayBuffer
  | Blob
  | { bytes: Uint8Array | ArrayBuffer; fileName?: string }
  | OfdDocument
  | OfdEditableModel

export interface OfdAgentSessionOptions {
  documentId?: string
  defaultMode?: OfficeEditApplyMode
  defaultAuthor?: string
  onModelChange?: () => void
}

export interface OfdEditableSession extends OfficeEditableSession<"ofd"> {
  readonly model: OfdEditableModel
  readonly isSigned: boolean
  exportOfdAsPdf(): Uint8Array
  getDocumentRevision(): OfficeDocumentRevision
  dispose(): void
}

const ASYNC_DISPOSE_SYMBOL: symbol = (() => {
  if (typeof Symbol !== "undefined") {
    const candidate: unknown = Reflect.get(Symbol, "asyncDispose")
    if (typeof candidate === "symbol") return candidate
  }
  return Symbol.for("Symbol.asyncDispose")
})()

const READ_ONLY_TOOLS: readonly string[] = [
  "read_ofd_outline_and_tags",
  "read_ofd_page_text",
  "verify_ofd_seals",
]

const SEAL_PROTECTED_TOOLS: ReadonlySet<string> = new Set([
  "replace_ofd_text_object",
  "redact_ofd_region",
  "merge_ofd_template",
])

const RECT_MM_SCHEMA = {
  type: "object",
  properties: {
    x: { type: "number" },
    y: { type: "number" },
    width: { type: "number" },
    height: { type: "number" },
  },
}

const BASE_TOOLS: readonly OfficeAgentToolDefinition[] = [
  {
    name: "read_ofd_outline_and_tags",
    format: "ofd",
    description: "Read document outlines, custom XML tags (e.g. e-invoice fields), attachments, and electronic seals metadata.",
    readOnly: true,
    parameters: {
      type: "object",
      properties: {},
      additionalProperties: false,
    },
  },
  {
    name: "read_ofd_page_text",
    format: "ofd",
    description: "Read extracted text lines and TextObject IDs/boundaries from an OFD page.",
    readOnly: true,
    parameters: {
      type: "object",
      properties: {
        pageIndex: { type: "integer", minimum: 0 },
      },
      required: ["pageIndex"],
      additionalProperties: false,
    },
  },
  {
    name: "verify_ofd_seals",
    format: "ofd",
    description: "Inspect and structurally verify all electronic seals in the OFD document, reporting seal count, statuses/levels, and signed page references.",
    readOnly: true,
    parameters: {
      type: "object",
      properties: {},
      additionalProperties: false,
    },
  },
  {
    name: "highlight_ofd_region",
    format: "ofd",
    description: "Add a non-destructive Highlight annotation over a millimeter region (flat x/y/width/height or nested rectMm) without modifying signed pages.",
    parameters: {
      type: "object",
      properties: {
        pageIndex: { type: "integer", minimum: 0 },
        x: { type: "number" },
        y: { type: "number" },
        width: { type: "number", minimum: 0.1 },
        height: { type: "number", minimum: 0.1 },
        rectMm: RECT_MM_SCHEMA,
        color: { type: "string" },
        remark: { type: "string" },
      },
      required: ["pageIndex"],
      additionalProperties: false,
    },
  },
  {
    name: "add_ofd_comment",
    format: "ofd",
    description: "Add a Comment annotation note on an OFD page without modifying signed pages (accepts flat x/y/width/height + remark OR rectMm + content).",
    parameters: {
      type: "object",
      properties: {
        pageIndex: { type: "integer", minimum: 0 },
        x: { type: "number" },
        y: { type: "number" },
        width: { type: "number" },
        height: { type: "number" },
        rectMm: RECT_MM_SCHEMA,
        remark: { type: "string", minLength: 1 },
        content: { type: "string", minLength: 1 },
        creator: { type: "string" },
      },
      required: ["pageIndex"],
      additionalProperties: false,
    },
  },
  {
    name: "insert_ofd_freetext",
    format: "ofd",
    description: "Insert a FreeText annotation box on an OFD page.",
    parameters: {
      type: "object",
      properties: {
        pageIndex: { type: "integer", minimum: 0 },
        x: { type: "number" },
        y: { type: "number" },
        width: { type: "number", minimum: 1 },
        height: { type: "number", minimum: 1 },
        rectMm: RECT_MM_SCHEMA,
        text: { type: "string", minLength: 1 },
        color: { type: "string" },
      },
      required: ["pageIndex", "text"],
      additionalProperties: false,
    },
  },
  {
    name: "place_ofd_stamp",
    format: "ofd",
    description: "Place a raster stamp annotation image (data URL) on an OFD page.",
    parameters: {
      type: "object",
      properties: {
        pageIndex: { type: "integer", minimum: 0 },
        x: { type: "number" },
        y: { type: "number" },
        width: { type: "number", minimum: 1 },
        height: { type: "number", minimum: 1 },
        rectMm: RECT_MM_SCHEMA,
        dataUrl: { type: "string", minLength: 1 },
        remark: { type: "string" },
      },
      required: ["pageIndex", "dataUrl"],
      additionalProperties: false,
    },
  },
  {
    name: "redact_ofd_region",
    format: "ofd",
    description: "Mark a region for opaque black redaction (flat x/y/width/height or nested rectMm). Blocked with POLICY_DENIED on sealed documents.",
    parameters: {
      type: "object",
      properties: {
        pageIndex: { type: "integer", minimum: 0 },
        x: { type: "number" },
        y: { type: "number" },
        width: { type: "number", minimum: 0.5 },
        height: { type: "number", minimum: 0.5 },
        rectMm: RECT_MM_SCHEMA,
        remark: { type: "string" },
      },
      required: ["pageIndex"],
      additionalProperties: false,
    },
  },
]

const REPLACE_TEXT_TOOL: OfficeAgentToolDefinition = {
  name: "replace_ofd_text_object",
  format: "ofd",
  description: "Replace text inside a TextObject by ID (objectId / textObjectId + newText) or find/replacement on a page. Blocked with POLICY_DENIED when electronic seals are present (signs.length > 0).",
  parameters: {
    type: "object",
    properties: {
      pageIndex: { type: "integer", minimum: 0 },
      objectId: { type: ["string", "number"] },
      textObjectId: { type: ["string", "number"] },
      newText: { type: "string" },
      find: { type: "string", minLength: 1 },
      replacement: { type: "string" },
    },
    required: ["pageIndex"],
    additionalProperties: false,
  },
}

const MERGE_TEMPLATE_TOOL: OfficeAgentToolDefinition = {
  name: "merge_ofd_template",
  format: "ofd",
  description: "Replace {{key}} placeholders inside unsigned OFD TextObjects while preserving OFD.xml and PublicRes.xml SHA-256. Blocked with POLICY_DENIED on sealed documents.",
  parameters: {
    type: "object",
    properties: {
      data: { type: "object" },
    },
    required: ["data"],
    additionalProperties: false,
  },
}

export const OFD_AGENT_TOOLS: readonly OfficeAgentToolDefinition[] = Object.freeze<OfficeAgentToolDefinition[]>([
  ...BASE_TOOLS,
  REPLACE_TEXT_TOOL,
  MERGE_TEMPLATE_TOOL,
])

interface PendingMutationAction {
  apply: () => OfdAnnotation | boolean | { applied: boolean; matchCount?: number; replacedObjects?: number }
  summary: string
  beforePreview?: string
  afterPreview?: string
  createdAnnotId?: string
}

function asRectMm(args: Readonly<Record<string, unknown>>, defaultW = 40, defaultH = 14): OfdRectMm {
  const nested = args.rectMm && typeof args.rectMm === "object"
    ? (args.rectMm as Record<string, unknown>)
    : undefined
  const src = nested ?? args
  return {
    x: Number(src.x ?? 0),
    y: Number(src.y ?? 0),
    width: Number(src.width ?? defaultW),
    height: Number(src.height ?? defaultH),
  }
}

function hasValidRectMm(args: Readonly<Record<string, unknown>>, requireSize: boolean): boolean {
  const nested = args.rectMm && typeof args.rectMm === "object"
    ? (args.rectMm as Record<string, unknown>)
    : undefined
  const src = nested ?? args
  if (typeof src.x !== "number" || !Number.isFinite(src.x)) return false
  if (typeof src.y !== "number" || !Number.isFinite(src.y)) return false
  if (requireSize) {
    if (typeof src.width !== "number" || !Number.isFinite(src.width) || src.width <= 0) return false
    if (typeof src.height !== "number" || !Number.isFinite(src.height) || src.height <= 0) return false
  }
  return true
}

function escapeOfdRegExp(str: string): string {
  return str.replace(/[.*+?^${}()|[\]\\]/gu, "\\$&")
}

function isOfdEditableModel(value: unknown): value is OfdEditableModel {
  return Boolean(value && typeof value === "object" && "exportBytes" in value && "addAnnotation" in value)
}

function isBytesSourceObject(
  value: unknown,
): value is { bytes: Uint8Array | ArrayBuffer; fileName?: string } {
  return Boolean(
    value &&
    typeof value === "object" &&
    "bytes" in value &&
    ((value as { bytes?: unknown }).bytes instanceof Uint8Array ||
      (value as { bytes?: unknown }).bytes instanceof ArrayBuffer),
  )
}

function isBlobLike(value: unknown): value is Blob {
  return typeof Blob !== "undefined" && value instanceof Blob
}

function toUint8Array(data: Uint8Array | ArrayBuffer): Uint8Array {
  return data instanceof Uint8Array ? data : new Uint8Array(data)
}

function createDisposedError(): Error & { code: OfficeAgentErrorCode } {
  const err = new Error("OFD agent session has been disposed.") as Error & {
    code: OfficeAgentErrorCode
  }
  err.code = "SESSION_DISPOSED"
  return err
}

function stripOfdExtension(fileName: string | undefined): string | undefined {
  const trimmed = fileName?.trim()
  if (!trimmed) return undefined
  return trimmed.replace(/\.ofd$/i, "") || trimmed
}

/**
 * Create a synchronous headless OFD agent session from bytes, a parsed
 * `OfdDocument`, or an existing `OfdEditableModel`.
 */
export function createOfdAgentSession(
  input: Uint8Array | ArrayBuffer | { bytes: Uint8Array | ArrayBuffer; fileName?: string } | OfdDocument | OfdEditableModel,
  options: OfdAgentSessionOptions = {},
): OfdEditableSession {
  let derivedDocId: string | undefined
  let model: OfdEditableModel

  if (isOfdEditableModel(input)) {
    model = input
  } else if (input instanceof Uint8Array || input instanceof ArrayBuffer) {
    model = createOfdDocumentModel(toUint8Array(input))
  } else if (isBytesSourceObject(input)) {
    derivedDocId = stripOfdExtension(input.fileName)
    model = createOfdDocumentModel(toUint8Array(input.bytes))
  } else {
    model = createOfdDocumentModel(input)
  }

  const documentId =
    options.documentId ?? derivedDocId ?? model.document.docInfo.docId ?? "ofd-document"
  const defaultMode: OfficeEditApplyMode = options.defaultMode ?? "review"
  const defaultAuthor = options.defaultAuthor ?? "Agent"
  const proposalStore = createOfficeProposalStore()
  const pendingActions = new Map<string, PendingMutationAction>()
  const listeners = new Set<(state: OfficeEditableSessionState) => void>()
  let revisionCounter = 1
  let disposed = false
  let transactionQueue: Promise<unknown> = Promise.resolve()

  function buildState(): OfficeEditableSessionState {
    return {
      format: "ofd",
      sourceFormat: "ofd",
      defaultExportFormat: "ofd",
      isConvertedFromLegacy: false,
      isDirty: model.isDirty,
      canUndo: model.canUndo,
      canRedo: model.canRedo,
      pendingProposals: proposalStore.getPending(),
    }
  }

  function emit(): void {
    if (disposed) return
    revisionCounter += 1
    options.onModelChange?.()
    const snapshot = buildState()
    for (const listener of [...listeners]) {
      listener(snapshot)
    }
  }

  const unsubModel = model.subscribe(() => {
    emit()
  })

  function getAgentTools(): readonly OfficeAgentToolDefinition[] {
    if (model.document.signs.length === 0) {
      return [...OFD_AGENT_TOOLS]
    }
    return [...BASE_TOOLS]
  }

  function getToolByName(name: string): OfficeAgentToolDefinition | undefined {
    return getAgentTools().find((t) => t.name === name)
  }

  async function executeReadOnlyTool(call: OfficeAgentToolCall): Promise<OfficeAgentToolCallResult> {
    const doc = model.document
    if (call.tool === "read_ofd_outline_and_tags") {
      return {
        tool: call.tool,
        ok: true,
        data: {
          pageCount: doc.pages.length,
          outlines: doc.outlines,
          customTags: doc.customTags,
          attachments: doc.attachments.map((a) => ({
            id: a.id,
            name: a.name,
            format: a.format,
            size: a.size,
          })),
          seals: doc.seals.map((s) => ({
            signId: s.signId,
            sealName: s.sealName,
            pictureType: s.pictureType,
            pageIndex: s.pageIndex,
            boundaryMm: s.boundaryMm,
            verificationLevel: s.verificationLevel,
          })),
        },
      }
    }
    if (call.tool === "read_ofd_page_text") {
      const pageIndex = Number(call.args.pageIndex)
      const page = doc.pages[pageIndex]
      if (!page) {
        return { tool: call.tool, ok: false, error: `Page index ${pageIndex} out of range` }
      }
      const textObjects = page.layers.flatMap((l) =>
        l.objects
          .filter((o) => o.kind === "text")
          .map((o) => ({
            id: o.id,
            text: o.text,
            boundaryMm: o.boundaryMm,
            cgTransformCount: o.cgTransforms.length,
          })),
      )
      return {
        tool: call.tool,
        ok: true,
        data: {
          pageIndex,
          widthMm: page.widthMm,
          heightMm: page.heightMm,
          texts: page.texts,
          textObjects,
        },
      }
    }
    if (call.tool === "verify_ofd_seals") {
      const verificationResults = await verifyOfdSeals(doc, (input) => ({
        status: "unknown",
        signerName: input.seal.company ?? input.seal.sealName,
        reason: input.seal.structuralDigests && Object.keys(input.seal.structuralDigests).length > 0
          ? "Structural seal metadata parsed (SM2/SM3 CA cryptographic verifier not supplied)."
          : "Structural seal metadata parsed without digest entries.",
      }))
      return {
        tool: call.tool,
        ok: true,
        data: {
          sealCount: doc.seals.length,
          isSigned: doc.signs.length > 0,
          verificationLevel: doc.verificationLevel,
          seals: doc.seals.map((s) => {
            const vr = verificationResults[s.signId]
            return {
              signId: s.signId,
              type: s.type,
              sealName: s.sealName,
              company: s.company,
              providerName: s.providerName,
              signatureMethod: s.signatureMethod,
              signatureDateTime: s.signatureDateTime,
              pageIndex: s.pageIndex,
              boundaryMm: s.boundaryMm,
              status: vr?.status ?? "unknown",
              reason: vr?.reason,
              verificationLevel: s.verificationLevel,
              signedPageRefs: s.stampAnnots.map((a) => ({
                id: a.id,
                pageRef: a.pageRef,
                pageIndex: a.pageIndex,
                boundaryMm: a.boundaryMm,
              })),
              structuralDigestCount: Object.keys(s.structuralDigests ?? {}).length,
              hasSealBytes: Boolean(s.sealPath && doc.rawEntries[s.sealPath]),
              hasSignedValueBytes: Boolean(s.signedValuePath && doc.rawEntries[s.signedValuePath]),
            }
          }),
        },
      }
    }
    return { tool: call.tool, ok: false, error: `Unknown read-only tool: ${call.tool}` }
  }

  function buildMutationAction(
    call: OfficeAgentToolCall,
    author: string,
  ): PendingMutationAction | { error: string; errorCode?: OfficeAgentErrorCode } {
    const args = call.args

    if (SEAL_PROTECTED_TOOLS.has(call.tool) && model.document.signs.length > 0) {
      return {
        error: `${call.tool} is blocked because electronic seals are present`,
        errorCode: "POLICY_DENIED",
      }
    }

    if (call.tool === "merge_ofd_template") {
      const data = args.data && typeof args.data === "object"
        ? (args.data as Record<string, unknown>)
        : undefined
      if (!data) return { error: "data must be an object", errorCode: "INVALID_PARAMS" }
      const entries = Object.entries(data).map(([k, v]) => [k, v === undefined || v === null ? "" : String(v)] as const)
      if (entries.length === 0) {
        return {
          summary: "Merge OFD template (no data keys)",
          apply: () => ({ applied: true, matchCount: 0, replacedObjects: 0 }),
        }
      }
      const valueByKey = new Map(entries)
      const pattern = new RegExp(`\\{\\{\\s*(${entries.map(([k]) => escapeOfdRegExp(k)).join("|")})\\s*\\}\\}`, "gu")
      const planned: Array<{ pageIndex: number; objectId: string; newText: string; count: number }> = []
      let totalMatches = 0

      for (const page of model.document.pages) {
        for (const layer of page.layers) {
          for (const obj of layer.objects) {
            if (obj.kind !== "text") continue
            let count = 0
            const nextText = obj.text.replace(pattern, (_m, key: string) => {
              if (!valueByKey.has(key)) return _m
              count += 1
              return valueByKey.get(key)!
            })
            if (count > 0 && nextText !== obj.text) {
              totalMatches += count
              planned.push({ pageIndex: page.pageIndex, objectId: obj.id, newText: nextText, count })
            }
          }
        }
      }

      return {
        summary: `Merge OFD template (${totalMatches} placeholder(s))`,
        afterPreview: `${planned.length} text object(s) updated`,
        apply: () => {
          let replacedObjects = 0
          for (const item of planned) {
            if (model.replaceTextObject(item.pageIndex, item.objectId, item.newText)) {
              replacedObjects += 1
            }
          }
          return { applied: replacedObjects > 0 || planned.length === 0, matchCount: totalMatches, replacedObjects }
        },
      }
    }

    const pageIndex = Number(args.pageIndex)
    if (!Number.isInteger(pageIndex) || pageIndex < 0 || pageIndex >= model.document.pages.length) {
      return { error: `Page index ${String(args.pageIndex)} out of range`, errorCode: "INVALID_PARAMS" }
    }

    switch (call.tool) {
      case "highlight_ofd_region": {
        if (!hasValidRectMm(args, true)) {
          return { error: "highlight_ofd_region requires x/y/width/height or rectMm", errorCode: "INVALID_PARAMS" }
        }
        const rect = asRectMm(args)
        return {
          summary: `Highlight region on page ${pageIndex + 1}`,
          afterPreview: String(args.remark ?? `${rect.x},${rect.y} ${rect.width}x${rect.height}mm`),
          apply: () =>
            model.addAnnotation({
              type: "Highlight",
              pageIndex,
              boundaryMm: rect,
              color: typeof args.color === "string" ? args.color : undefined,
              remark: typeof args.remark === "string" ? args.remark : undefined,
              creator: author,
            }),
        }
      }
      case "add_ofd_comment": {
        if (!hasValidRectMm(args, false)) {
          return { error: "add_ofd_comment requires x/y or rectMm", errorCode: "INVALID_PARAMS" }
        }
        const remarkRaw = typeof args.remark === "string" && args.remark.length > 0
          ? args.remark
          : typeof args.content === "string" && args.content.length > 0
            ? args.content
            : ""
        if (!remarkRaw) {
          return { error: "add_ofd_comment requires remark or content", errorCode: "INVALID_PARAMS" }
        }
        const rect = asRectMm(args, 42, 14)
        return {
          summary: `Add comment on page ${pageIndex + 1}`,
          afterPreview: remarkRaw,
          apply: () =>
            model.addAnnotation({
              type: "Comment",
              pageIndex,
              boundaryMm: rect,
              remark: remarkRaw,
              creator: typeof args.creator === "string" ? args.creator : author,
            }),
        }
      }
      case "insert_ofd_freetext": {
        if (!hasValidRectMm(args, false)) {
          return { error: "insert_ofd_freetext requires x/y or rectMm", errorCode: "INVALID_PARAMS" }
        }
        const rect = asRectMm(args, 52, 12)
        const text = String(args.text)
        return {
          summary: `Insert free text on page ${pageIndex + 1}`,
          afterPreview: text,
          apply: () =>
            model.addAnnotation({
              type: "FreeText",
              pageIndex,
              boundaryMm: rect,
              remark: text,
              color: typeof args.color === "string" ? args.color : undefined,
              creator: author,
            }),
        }
      }
      case "place_ofd_stamp": {
        if (!hasValidRectMm(args, true)) {
          return { error: "place_ofd_stamp requires x/y/width/height or rectMm", errorCode: "INVALID_PARAMS" }
        }
        const rect = asRectMm(args, 36, 36)
        const dataUrl = String(args.dataUrl)
        return {
          summary: `Place stamp on page ${pageIndex + 1}`,
          afterPreview: typeof args.remark === "string" ? args.remark : "Stamp image",
          apply: () =>
            model.addAnnotation({
              type: "Stamp",
              pageIndex,
              boundaryMm: rect,
              dataUrl,
              remark: typeof args.remark === "string" ? args.remark : undefined,
              creator: author,
            }),
        }
      }
      case "redact_ofd_region": {
        if (!hasValidRectMm(args, true)) {
          return { error: "redact_ofd_region requires x/y/width/height or rectMm", errorCode: "INVALID_PARAMS" }
        }
        const rect = asRectMm(args, 30, 8)
        return {
          summary: `Redact region on page ${pageIndex + 1}`,
          afterPreview: typeof args.remark === "string" ? args.remark : "Redacted area",
          apply: () =>
            model.redactRegion(pageIndex, rect, {
              remark: typeof args.remark === "string" ? args.remark : undefined,
            }),
        }
      }
      case "replace_ofd_text_object": {
        const page = model.document.pages[pageIndex]!
        const rawId = args.objectId ?? args.textObjectId
        const findStr = typeof args.find === "string" ? args.find : undefined
        const replacementStr = typeof args.replacement === "string"
          ? args.replacement
          : args.replacement !== undefined
            ? String(args.replacement)
            : undefined

        if (rawId !== undefined && rawId !== null && String(rawId).trim() !== "") {
          const objectId = String(rawId).trim()
          const newText = String(args.newText ?? replacementStr ?? "")
          const targetObj = page.layers
            .flatMap((l) => l.objects)
            .find((o) => o.kind === "text" && o.id === objectId)
          if (!targetObj || targetObj.kind !== "text") {
            return { error: `TextObject "${objectId}" not found on page ${pageIndex}` }
          }
          const beforeText = targetObj.text
          return {
            summary: `Replace TextObject ${objectId} on page ${pageIndex + 1}`,
            beforePreview: beforeText,
            afterPreview: newText,
            apply: () => model.replaceTextObject(pageIndex, objectId, newText),
          }
        }

        if (findStr) {
          const rep = replacementStr ?? String(args.newText ?? "")
          const matches: Array<{ objectId: string; beforeText: string; afterText: string }> = []
          for (const layer of page.layers) {
            for (const obj of layer.objects) {
              if (obj.kind === "text" && obj.text.includes(findStr)) {
                matches.push({
                  objectId: obj.id,
                  beforeText: obj.text,
                  afterText: obj.text.split(findStr).join(rep),
                })
              }
            }
          }
          if (matches.length === 0) {
            return { error: `Text "${findStr}" not found on page ${pageIndex}` }
          }
          return {
            summary: `Replace "${findStr}" on page ${pageIndex + 1} (${matches.length} object(s))`,
            beforePreview: matches[0]!.beforeText,
            afterPreview: matches[0]!.afterText,
            apply: () => {
              let count = 0
              for (const m of matches) {
                if (model.replaceTextObject(pageIndex, m.objectId, m.afterText)) {
                  count += 1
                }
              }
              return { applied: count > 0, replacedObjects: count }
            },
          }
        }

        return {
          error: "replace_ofd_text_object requires objectId/textObjectId + newText OR find + replacement",
          errorCode: "INVALID_PARAMS",
        }
      }
      default:
        return { error: `Unsupported OFD tool: ${call.tool}` }
    }
  }

  function getDocumentRevision(): OfficeDocumentRevision {
    return {
      format: "ofd",
      documentId,
      revision: String(revisionCounter),
    }
  }

  async function runAgentTransaction(
    txn: OfficeAgentTransactionInput,
    txnOptions: { mode?: OfficeEditApplyMode; author?: string } = {},
  ): Promise<OfficeAgentTransactionResult> {
    const mode = txnOptions.mode ?? defaultMode
    const author = txnOptions.author ?? defaultAuthor
    const batchId = txn.id?.trim() || createOfficeTransactionId("ofd_txn")

    if (disposed) {
      return {
        batchId,
        applied: false,
        mode,
        results: [],
        proposals: [],
        documentRevision: getDocumentRevision(),
        errorCode: "SESSION_DISPOSED",
      }
    }

    const currentRevision = getDocumentRevision()
    if (txn.expectedRevision !== undefined && txn.expectedRevision !== currentRevision.revision) {
      return {
        batchId,
        applied: false,
        mode,
        results: [],
        proposals: [],
        documentRevision: currentRevision,
        errorCode: "REVISION_CONFLICT",
      }
    }

    const results: OfficeAgentToolCallResult[] = []
    const proposals: OfficeEditProposal[] = []
    let appliedAny = false

    for (const call of txn.calls) {
      if (SEAL_PROTECTED_TOOLS.has(call.tool) && model.document.signs.length > 0) {
        results.push({
          tool: call.tool,
          ok: false,
          error: `${call.tool} is disabled because electronic seals are present`,
          errorCode: "POLICY_DENIED",
        })
        continue
      }

      const def = getToolByName(call.tool)
      if (!def) {
        results.push({
          tool: call.tool,
          ok: false,
          error: `Unknown tool: ${call.tool}`,
          errorCode: "INVALID_PARAMS",
        })
        continue
      }

      const validation = validateOfficeAgentToolCall(def, call)
      if (!validation.ok) {
        results.push({
          tool: call.tool,
          ok: false,
          error: validation.errors.join("; "),
          errorCode: "INVALID_PARAMS",
        })
        continue
      }

      if (READ_ONLY_TOOLS.includes(call.tool)) {
        results.push(await executeReadOnlyTool(call))
        continue
      }

      const action = buildMutationAction(call, author)
      if ("error" in action) {
        results.push({
          tool: call.tool,
          ok: false,
          error: action.error,
          errorCode: action.errorCode ?? "TOOL_FAILED",
        })
        continue
      }

      if (mode === "immediate") {
        const outcome = action.apply()
        const ok = typeof outcome === "object" && outcome !== null && "applied" in outcome
          ? Boolean(outcome.applied)
          : Boolean(outcome)
        appliedAny = appliedAny || ok
        results.push({
          tool: call.tool,
          ok,
          data: typeof outcome === "object" ? outcome : { applied: ok },
        })
      } else {
        const proposalId = createOfficeTransactionId("ofd_prop")
        const proposal: OfficeEditProposal = {
          id: proposalId,
          batchId,
          format: "ofd",
          status: "pending",
          summary: action.summary,
          author,
          createdAt: new Date().toISOString(),
          target: call.target,
          beforePreview: action.beforePreview,
          afterPreview: action.afterPreview,
          metadata: {
            tool: call.tool,
            ...(call.args.pageIndex !== undefined ? { pageIndex: Number(call.args.pageIndex) } : {}),
          },
        }
        proposalStore.add(proposal)
        pendingActions.set(proposalId, action)
        proposals.push(proposal)
        results.push({ tool: call.tool, ok: true, proposalId })
      }
    }

    if (proposals.length > 0) {
      emit()
    }

    const firstErrorCode =
      !appliedAny && proposals.length === 0
        ? results.find((r) => !r.ok && r.errorCode)?.errorCode
        : undefined

    return {
      batchId,
      applied: appliedAny,
      mode,
      results,
      proposals,
      documentRevision: getDocumentRevision(),
      ...(firstErrorCode ? { errorCode: firstErrorCode } : {}),
    }
  }

  function applyAgentTransaction(
    txn: OfficeAgentTransactionInput,
    txnOptions: { mode?: OfficeEditApplyMode; author?: string } = {},
  ): Promise<OfficeAgentTransactionResult> {
    const task = transactionQueue.then(
      () => runAgentTransaction(txn, txnOptions),
      () => runAgentTransaction(txn, txnOptions),
    )
    transactionQueue = task.then(
      () => undefined,
      () => undefined,
    )
    return task
  }

  function acceptProposal(proposalId: string): boolean {
    if (disposed) return false
    const action = pendingActions.get(proposalId)
    if (!action) return false
    const accepted = proposalStore.accept(proposalId)
    if (!accepted) return false
    pendingActions.delete(proposalId)
    action.apply()
    emit()
    return true
  }

  function rejectProposal(proposalId: string): boolean {
    if (disposed) return false
    const rejected = proposalStore.reject(proposalId)
    if (!rejected) return false
    pendingActions.delete(proposalId)
    emit()
    return true
  }

  function acceptAllProposals(batchId?: string): number {
    if (disposed) return 0
    const matching = proposalStore
      .getPending()
      .filter((p) => batchId === undefined || p.batchId === batchId)
    let count = 0
    for (const p of matching) {
      if (acceptProposal(p.id)) count += 1
    }
    return count
  }

  function rejectAllProposals(batchId?: string): number {
    if (disposed) return 0
    const matching = proposalStore
      .getPending()
      .filter((p) => batchId === undefined || p.batchId === batchId)
    let count = 0
    for (const p of matching) {
      if (rejectProposal(p.id)) count += 1
    }
    return count
  }

  async function toBytes(exportOptions: OfficeExportBytesOptions = {}): Promise<Uint8Array> {
    if (disposed) throw createDisposedError()
    const requested = exportOptions.mode
    const mode: OfdSaveMode = requested === "rewrite"
      ? "rewrite"
      : requested === "incremental"
        ? "incremental"
        : model.getRecommendedSaveMode()
    return model.exportBytes({ mode })
  }

  async function saveToLocal(saveOptions: OfficeSaveLocalOptions = {}): Promise<OfficeSaveLocalResult> {
    const bytes = await toBytes({ mode: saveOptions.mode, signal: saveOptions.signal })
    return saveBytesToLocal(bytes, {
      ...saveOptions,
      fileName: saveOptions.fileName ?? `${documentId}.ofd`,
      mimeType: saveOptions.mimeType ?? "application/ofd",
    })
  }

  function dispose(): void {
    if (disposed) return
    disposed = true
    unsubModel()
    listeners.clear()
    pendingActions.clear()
  }

  const session: OfdEditableSession = {
    format: "ofd",
    sourceFormat: "ofd",
    defaultExportFormat: "ofd",
    isConvertedFromLegacy: false,
    get model() {
      return model
    },
    get isSigned() {
      return model.isSigned
    },
    getState: buildState,
    subscribe(listener) {
      if (disposed) return () => undefined
      listeners.add(listener)
      return () => {
        listeners.delete(listener)
      }
    },
    getAgentTools,
    applyAgentTransaction,
    acceptProposal,
    rejectProposal,
    acceptAllProposals,
    rejectAllProposals,
    undo: () => (disposed ? false : model.undo()),
    redo: () => (disposed ? false : model.redo()),
    toBytes,
    saveToLocal,
    exportOfdAsPdf: () => {
      if (disposed) throw createDisposedError()
      return model.exportPdf()
    },
    getDocumentRevision,
    dispose,
  }

  Object.defineProperty(session, ASYNC_DISPOSE_SYMBOL, {
    value: () => Promise.resolve(dispose()),
    configurable: true,
    enumerable: false,
    writable: true,
  })

  return session
}

/**
 * Open a headless OFD agent session from any supported binary/model source,
 * including asynchronous `Blob` inputs.
 */
export async function openOfdAgentSession(
  source: OfdAgentSessionSource,
  options: OfdAgentSessionOptions = {},
): Promise<OfdEditableSession> {
  if (isBlobLike(source)) {
    const bytes = new Uint8Array(await source.arrayBuffer())
    return createOfdAgentSession(bytes, options)
  }
  return createOfdAgentSession(source, options)
}
