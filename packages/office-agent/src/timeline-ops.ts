/**
 * Pure TypeScript, browser- and Node-safe PPTX `<p:timing>` timeline
 * inspection and surgical mutation.
 *
 * Updates ONLY the target slide XML while leaving every other slide and
 * embedded media part 100% byte-identical.
 */

import { OfficeAgentError } from "./protocol"
import type { V2DocumentFormat } from "./media-ops"
import { assertXmlWellFormed } from "./raw-xml"
import {
  decodeUtf8,
  encodeUtf8,
  getXmlAttr,
  isZipBytes,
  readArchiveEntry,
  replaceArchiveEntry,
} from "./zip-utils"

export interface TimelineEffect {
  targetShapeId: string
  durationMs?: number
  delayMs?: number
  trigger?: string
  presetClass?: string
  effectType?: string
}

export interface InspectTimelineResult {
  slideIndex: number
  effects: TimelineEffect[]
}

export interface UpdateTimelineOptions {
  slideIndex: number
  targetShapeId: string
  durationMs?: number
  delayMs?: number
  trigger?: string
}

export interface UpdateTimelineResult {
  bytes: Uint8Array<ArrayBuffer>
  slideIndex: number
  effect: TimelineEffect
}

function escapeRegex(value: string): string {
  return value.replace(/[.*+?^${}()|[\]\\]/gu, "\\$&")
}

function normalizeTriggerToDisplay(nodeType: string | undefined): string | undefined {
  switch (nodeType) {
    case "clickEffect":
      return "onClick"
    case "withEffect":
      return "withPrevious"
    case "afterEffect":
      return "afterPrevious"
    default:
      return nodeType
  }
}

function normalizeTriggerToOoxml(trigger: string): string {
  switch (trigger) {
    case "onClick":
    case "click":
      return "clickEffect"
    case "withPrevious":
    case "with":
      return "withEffect"
    case "afterPrevious":
    case "after":
      return "afterEffect"
    default:
      return trigger
  }
}

function parseNumericMs(value: string | undefined): number | undefined {
  if (value === undefined || value === "indefinite") return undefined
  const num = Number(value)
  return Number.isFinite(num) ? num : undefined
}

function setOrRemoveXmlAttr(tagOpen: string, name: string, value: string | undefined): string {
  const attrRegex = new RegExp(`\\s+${escapeRegex(name)}\\s*=\\s*(?:"[^"]*"|'[^']*')`, "u")
  if (value === undefined) {
    return tagOpen.replace(attrRegex, "")
  }
  const replacement = ` ${name}="${value}"`
  if (attrRegex.test(tagOpen)) {
    return tagOpen.replace(attrRegex, replacement)
  }
  const closeIdx = tagOpen.endsWith("/>") ? tagOpen.length - 2 : tagOpen.length - 1
  return tagOpen.slice(0, closeIdx) + replacement + tagOpen.slice(closeIdx)
}

/**
 * Extracts the primary `<p:timing>` block from a slide XML string.
 * When wrapped in `<mc:AlternateContent>`, prefers the `<mc:Choice>` branch
 * so effects are not double-counted alongside `<mc:Fallback>`.
 */
function extractPrimaryTimingXml(slideXml: string): string | null {
  const choiceMatch = /<mc:Choice\b[^>]*>([\s\S]*?)<\/mc:Choice>/u.exec(slideXml)
  if (choiceMatch) {
    const timingInChoice = /<p:timing\b[\s\S]*?<\/p:timing>/u.exec(choiceMatch[1]!)
    if (timingInChoice) return timingInChoice[0]
  }
  const direct = /<p:timing\b[\s\S]*?<\/p:timing>/u.exec(slideXml)
  return direct ? direct[0] : null
}

function findEnclosingAttr(xmlBefore: string, tagName: string, attrName: string): string | undefined {
  const regex = new RegExp(`<${escapeRegex(tagName)}\\b([^>]*?)>`, "gu")
  let last: string | undefined
  let match: RegExpExecArray | null
  while ((match = regex.exec(xmlBefore)) !== null) {
    const val = getXmlAttr(match[1] ?? "", attrName)
    if (val !== undefined) last = val
  }
  return last
}

function findEnclosingDelayMs(xmlBefore: string): number | undefined {
  const regex = /<p:stCondLst>\s*<p:cond\b([^>]*?)\/?>/gu
  let last: number | undefined
  let match: RegExpExecArray | null
  while ((match = regex.exec(xmlBefore)) !== null) {
    const delay = parseNumericMs(getXmlAttr(match[1] ?? "", "delay"))
    if (delay !== undefined) last = delay
  }
  return last
}

function parseEffectsFromTiming(timingXml: string): TimelineEffect[] {
  const effects: TimelineEffect[] = []

  // 1. Animation effects (<p:animEffect>, <p:anim>, <p:set>, <p:animScale>, <p:animRot>, <p:animClr>, <p:animMotion>)
  const animRegex = /<p:(animEffect|anim|set|animScale|animRot|animClr|animMotion)\b([^>]*)>([\s\S]*?)<\/p:\1>/gu
  let match: RegExpExecArray | null
  while ((match = animRegex.exec(timingXml)) !== null) {
    const tag = match[1]!
    const attrs = match[2] ?? ""
    const body = match[3] ?? ""
    const spTgt = /<p:spTgt\b([^>]*?)\/?>/u.exec(body)
    const targetShapeId = spTgt ? getXmlAttr(spTgt[1] ?? "", "spid") : undefined
    if (!targetShapeId) continue

    const cTnMatch = /<p:cTn\b([^>]*?)\/?>/u.exec(body)
    const durationMs = cTnMatch ? parseNumericMs(getXmlAttr(cTnMatch[1] ?? "", "dur")) : undefined
    const before = timingXml.slice(0, match.index)
    const presetClass = findEnclosingAttr(before, "p:cTn", "presetClass")
    const nodeType = findEnclosingAttr(before, "p:cTn", "nodeType")
    const delayMs = findEnclosingDelayMs(before)
    const filter = getXmlAttr(attrs, "filter")

    effects.push({
      targetShapeId,
      durationMs,
      delayMs,
      trigger: normalizeTriggerToDisplay(nodeType),
      presetClass,
      effectType: filter ?? tag,
    })
  }

  // 2. Command actions (<p:cmd type="call" cmd="play">)
  const cmdRegex = /<p:cmd\b([^>]*)>([\s\S]*?)<\/p:cmd>/gu
  while ((match = cmdRegex.exec(timingXml)) !== null) {
    const attrs = match[1] ?? ""
    const body = match[2] ?? ""
    const spTgt = /<p:spTgt\b([^>]*?)\/?>/u.exec(body)
    const targetShapeId = spTgt ? getXmlAttr(spTgt[1] ?? "", "spid") : undefined
    if (!targetShapeId) continue

    const cmd = getXmlAttr(attrs, "cmd") ?? "call"
    const cTnMatch = /<p:cTn\b([^>]*?)\/?>/u.exec(body)
    const durationMs = cTnMatch ? parseNumericMs(getXmlAttr(cTnMatch[1] ?? "", "dur")) : undefined
    const before = timingXml.slice(0, match.index)
    const presetClass = findEnclosingAttr(before, "p:cTn", "presetClass")
    const nodeType = findEnclosingAttr(before, "p:cTn", "nodeType")
    const delayMs = findEnclosingDelayMs(before)

    effects.push({
      targetShapeId,
      durationMs,
      delayMs,
      trigger: normalizeTriggerToDisplay(nodeType),
      presetClass,
      effectType: `cmd:${cmd}`,
    })
  }

  // 3. Media nodes (<p:video>, <p:audio>)
  const mediaRegex = /<p:(video|audio)\b[^>]*>([\s\S]*?)<\/p:\1>/gu
  while ((match = mediaRegex.exec(timingXml)) !== null) {
    const tag = match[1]!
    const body = match[2] ?? ""
    const spTgt = /<p:spTgt\b([^>]*?)\/?>/u.exec(body)
    const targetShapeId = spTgt ? getXmlAttr(spTgt[1] ?? "", "spid") : undefined
    if (!targetShapeId) continue

    const cTnMatch = /<p:cTn\b([^>]*?)\/?>/u.exec(body)
    const durationMs = cTnMatch ? parseNumericMs(getXmlAttr(cTnMatch[1] ?? "", "dur")) : undefined
    effects.push({
      targetShapeId,
      durationMs,
      presetClass: "mediacall",
      effectType: tag,
    })
  }

  return effects
}

export async function inspectTimeline(
  bytes: Uint8Array,
  format: V2DocumentFormat,
  slideIndex: number,
): Promise<InspectTimelineResult> {
  if ((format !== "pptx" && format !== "pptm") || !isZipBytes(bytes)) {
    throw new OfficeAgentError(
      "FORMAT_UNSUPPORTED",
      `inspectTimeline is only supported for PPTX/PPTM archives (got "${format}").`,
    )
  }
  if (!Number.isInteger(slideIndex) || slideIndex < 0) {
    throw new OfficeAgentError("INVALID_PARAMS", `Invalid slideIndex: ${String(slideIndex)}.`)
  }
  const slidePart = `ppt/slides/slide${slideIndex + 1}.xml`
  const slideBytes = await readArchiveEntry(bytes, slidePart)
  if (!slideBytes) {
    throw new OfficeAgentError("INVALID_PARAMS", `Slide part "${slidePart}" not found.`)
  }
  const slideXml = decodeUtf8(slideBytes)
  const timingXml = extractPrimaryTimingXml(slideXml)
  if (!timingXml) {
    return { slideIndex, effects: [] }
  }
  return {
    slideIndex,
    effects: parseEffectsFromTiming(timingXml),
  }
}

export async function updateTimeline(
  bytes: Uint8Array,
  format: V2DocumentFormat,
  opts: UpdateTimelineOptions,
): Promise<UpdateTimelineResult> {
  if ((format !== "pptx" && format !== "pptm") || !isZipBytes(bytes)) {
    throw new OfficeAgentError(
      "FORMAT_UNSUPPORTED",
      `updateTimeline is only supported for PPTX/PPTM archives (got "${format}").`,
    )
  }
  if (!Number.isInteger(opts.slideIndex) || opts.slideIndex < 0) {
    throw new OfficeAgentError("INVALID_PARAMS", `Invalid slideIndex: ${String(opts.slideIndex)}.`)
  }
  if (!opts.targetShapeId) {
    throw new OfficeAgentError("INVALID_PARAMS", "targetShapeId is required.")
  }

  const slidePart = `ppt/slides/slide${opts.slideIndex + 1}.xml`
  const slideBytes = await readArchiveEntry(bytes, slidePart)
  if (!slideBytes) {
    throw new OfficeAgentError("INVALID_PARAMS", `Slide part "${slidePart}" not found.`)
  }
  let slideXml = decodeUtf8(slideBytes)

  const spidEsc = escapeRegex(opts.targetShapeId)
  const spidTargetRegex = new RegExp(`<p:spTgt\\b[^>]*\\bspid\\s*=\\s*["']${spidEsc}["']`, "u")
  let matched = false

  // Prioritize animation behavior blocks (<p:animEffect>/<p:anim>/<p:set>/...) targeting spid.
  // Match each block individually so we never cross sibling animation elements.
  slideXml = slideXml.replace(
    /<p:(animEffect|anim|set|animScale|animRot|animClr|animMotion)\b[^>]*>([\s\S]*?)<\/p:\1>/gu,
    (block) => {
      if (matched || !spidTargetRegex.test(block)) return block
      matched = true
      if (opts.durationMs === undefined) return block
      const durStr = String(Math.max(0, Math.round(opts.durationMs)))
      return block.replace(/<p:cTn\b[^>]*\/?>/u, (tag) => setOrRemoveXmlAttr(tag, "dur", durStr))
    },
  )

  if (!matched) {
    // Fallback to <p:cmd> or <p:video>/<p:audio> targeting spid.
    slideXml = slideXml.replace(
      /<p:(cmd|video|audio)\b[^>]*>([\s\S]*?)<\/p:\1>/gu,
      (block) => {
        if (matched || !spidTargetRegex.test(block)) return block
        matched = true
        if (opts.durationMs === undefined) return block
        const durStr = String(Math.max(0, Math.round(opts.durationMs)))
        return block.replace(/<p:cTn\b[^>]*\/?>/u, (tag) => setOrRemoveXmlAttr(tag, "dur", durStr))
      },
    )
  }

  if (!matched) {
    throw new OfficeAgentError(
      "INVALID_PARAMS",
      `No timeline effect targeting shape id "${opts.targetShapeId}" found on slide ${opts.slideIndex}.`,
    )
  }

  // Update enclosing <p:cTn nodeType="..."> trigger and/or <p:cond delay="..."> if requested.
  if (opts.trigger !== undefined || opts.delayMs !== undefined) {
    if (opts.trigger !== undefined) {
      const ooxmlNodeType = normalizeTriggerToOoxml(opts.trigger)
      let triggerUpdated = false
      slideXml = slideXml.replace(
        /<p:par>\s*<p:cTn\b[^>]*\bpresetClass\s*=[^>]*>(?:(?!<p:par>)[\s\S])*?<\/p:par>/gu,
        (block) => {
          if (triggerUpdated || !spidTargetRegex.test(block)) return block
          triggerUpdated = true
          return block.replace(/<p:cTn\b[^>]*>/u, (tag) => setOrRemoveXmlAttr(tag, "nodeType", ooxmlNodeType))
        },
      )
    }
    if (opts.delayMs !== undefined) {
      const delayStr = String(Math.max(0, Math.round(opts.delayMs)))
      const delayRegex = new RegExp(
        `(<p:stCondLst>\\s*<p:cond\\b[^>]*\\/?>)([\\s\\S]*?<p:spTgt\\b[^>]*\\bspid\\s*=\\s*["']${spidEsc}["'])`,
        "u",
      )
      slideXml = slideXml.replace(delayRegex, (_full, condBlock: string, rest: string) =>
        condBlock.replace(/<p:cond\b[^>]*\/?>/u, (tag) => setOrRemoveXmlAttr(tag, "delay", delayStr)) + rest,
      )
    }
  }

  assertXmlWellFormed(slideXml, slidePart)
  const nextBytes = await replaceArchiveEntry(bytes, slidePart, encodeUtf8(slideXml))

  const updatedTiming = extractPrimaryTimingXml(slideXml)
  const effects = updatedTiming ? parseEffectsFromTiming(updatedTiming) : []
  const effect =
    effects.find((e) => e.targetShapeId === opts.targetShapeId) ?? {
      targetShapeId: opts.targetShapeId,
      durationMs: opts.durationMs,
      delayMs: opts.delayMs,
      trigger: opts.trigger,
    }

  return {
    bytes: nextBytes,
    slideIndex: opts.slideIndex,
    effect,
  }
}
