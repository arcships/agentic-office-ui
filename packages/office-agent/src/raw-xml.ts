import type { OfficeFormat } from "@arcships/office-interaction"
import { OfficeAgentError } from "./protocol"
import {
  assertSafeZipPartPath,
  decodeUtf8,
  detectPackageFormat,
  dirnameZip,
  encodeUtf8,
  normalizeZipPath,
  parseCentralDirectory,
  readArchiveEntry,
  replaceArchiveEntry,
  resolvePackageRelativePath,
  unzipArchive,
} from "./zip-utils"

export interface XmlWellFormedResult {
  ok: boolean
  message?: string
  line?: number
  column?: number
}

export interface RawPartInfo {
  part: string
  size: number
  compressedSize: number
  method: number
  isXml: boolean
  protected: boolean
}

export interface RawGetResult {
  part: string
  xml: string
  byteLength: number
  isXml: boolean
}

export interface RawSetInput {
  part: string
  xml?: string
  find?: string
  replace?: string
  allowCreate?: boolean
  format?: OfficeFormat
  readOnly?: boolean
}

export interface RawSetResult {
  bytes: Uint8Array<ArrayBuffer>
  part: string
  byteLength: number
  replacedCount: number
}

function positionOf(text: string, index: number): { line: number; column: number } {
  let line = 1
  let col = 1
  for (let i = 0; i < index && i < text.length; i += 1) {
    if (text.charCodeAt(i) === 10) {
      line += 1
      col = 1
    } else {
      col += 1
    }
  }
  return { line, column: col }
}

function isNameStartChar(ch: string): boolean {
  if (!ch) return false
  const c = ch.charCodeAt(0)
  return (
    (c >= 65 && c <= 90) ||
    (c >= 97 && c <= 122) ||
    c === 95 || // _
    c === 58 || // :
    c >= 0xc0
  )
}

function isNameChar(ch: string): boolean {
  if (!ch) return false
  const c = ch.charCodeAt(0)
  return (
    isNameStartChar(ch) ||
    (c >= 48 && c <= 57) || // 0-9
    c === 45 || // -
    c === 46 || // .
    c === 0xb7
  )
}

function isWs(ch: string | undefined): boolean {
  return ch === " " || ch === "\t" || ch === "\r" || ch === "\n"
}

function isXmlPartName(part: string): boolean {
  const lower = part.toLowerCase()
  return lower.endsWith(".xml") || lower.endsWith(".rels")
}

/**
 * Pure-TS strict XML 1.0 well-formedness validator.
 * Rejects unclosed tags, mismatched closing tags, duplicate attributes,
 * malformed quotes, invalid comments/CDATA, missing root, or multiple roots.
 * Does NOT rely on any browser HTML/DOM parser.
 */
export function validateXmlWellFormed(input: string): XmlWellFormedResult {
  if (typeof input !== "string") {
    return { ok: false, message: "XML input must be a string." }
  }
  const xml = input.startsWith("\uFEFF") ? input.slice(1) : input
  const len = xml.length
  let i = 0
  const stack: Array<{ name: string; pos: number }> = []
  let rootCount = 0
  let sawRoot = false

  const fail = (message: string, pos: number): XmlWellFormedResult => {
    const loc = positionOf(xml, pos)
    return { ok: false, message: `${message} (line ${loc.line}, column ${loc.column})`, line: loc.line, column: loc.column }
  }

  const checkEntities = (segment: string, basePos: number): XmlWellFormedResult | null => {
    let idx = segment.indexOf("&")
    while (idx !== -1) {
      const semi = segment.indexOf(";", idx + 1)
      if (semi === -1) {
        return fail("Unterminated entity reference", basePos + idx)
      }
      const entity = segment.slice(idx + 1, semi)
      const valid =
        entity === "amp" ||
        entity === "lt" ||
        entity === "gt" ||
        entity === "quot" ||
        entity === "apos" ||
        /^#\d+$/u.test(entity) ||
        /^#x[0-9a-fA-F]+$/u.test(entity)
      if (!valid) {
        return fail(`Invalid XML entity reference "&${entity};"`, basePos + idx)
      }
      idx = segment.indexOf("&", semi + 1)
    }
    return null
  }

  while (i < len) {
    const ch = xml[i]!
    if (ch === "<") {
      if (xml.startsWith("<!--", i)) {
        const end = xml.indexOf("-->", i + 4)
        if (end === -1) return fail("Unclosed XML comment", i)
        const body = xml.slice(i + 4, end)
        if (body.includes("--")) return fail('XML comment must not contain "--"', i + 4)
        i = end + 3
        continue
      }
      if (xml.startsWith("<![CDATA[", i)) {
        if (stack.length === 0) return fail("CDATA section is not allowed outside root element", i)
        const end = xml.indexOf("]]>", i + 9)
        if (end === -1) return fail("Unclosed CDATA section", i)
        i = end + 3
        continue
      }
      if (xml.startsWith("<?", i)) {
        const end = xml.indexOf("?>", i + 2)
        if (end === -1) return fail("Unclosed processing instruction", i)
        if (xml.startsWith("<?xml", i) && i !== 0 && isWs(xml[i + 5])) {
          return fail("XML declaration must appear at the very start of the document", i)
        }
        i = end + 2
        continue
      }
      if (xml.startsWith("<!DOCTYPE", i)) {
        let j = i + 9
        let depth = 0
        let quote: string | null = null
        while (j < len) {
          const c = xml[j]!
          if (quote) {
            if (c === quote) quote = null
          } else if (c === '"' || c === "'") {
            quote = c
          } else if (c === "[") {
            depth += 1
          } else if (c === "]") {
            if (depth > 0) depth -= 1
          } else if (c === ">" && depth === 0) {
            break
          }
          j += 1
        }
        if (j >= len) return fail("Unclosed DOCTYPE declaration", i)
        i = j + 1
        continue
      }
      if (xml.startsWith("</", i)) {
        const startPos = i
        i += 2
        const nameStart = i
        if (i >= len || !isNameStartChar(xml[i]!)) {
          return fail("Invalid closing tag name", startPos)
        }
        i += 1
        while (i < len && isNameChar(xml[i]!)) i += 1
        const closeName = xml.slice(nameStart, i)
        while (i < len && isWs(xml[i])) i += 1
        if (i >= len || xml[i] !== ">") {
          return fail(`Expected ">" to close tag </${closeName}>`, i)
        }
        i += 1
        const top = stack.pop()
        if (!top) {
          return fail(`Unexpected closing tag </${closeName}>`, startPos)
        }
        if (top.name !== closeName) {
          return fail(`Mismatched closing tag </${closeName}>; expected </${top.name}>`, startPos)
        }
        continue
      }

      // Opening or self-closing tag
      const tagStart = i
      i += 1
      if (i >= len || !isNameStartChar(xml[i]!)) {
        return fail("Invalid opening tag name", tagStart)
      }
      const nameStart = i
      i += 1
      while (i < len && isNameChar(xml[i]!)) i += 1
      const tagName = xml.slice(nameStart, i)

      if (stack.length === 0) {
        if (sawRoot) {
          return fail(`Multiple root elements found (<${tagName}>)`, tagStart)
        }
        sawRoot = true
        rootCount += 1
      }

      const attrs = new Set<string>()
      let selfClosing = false
      while (i < len) {
        while (i < len && isWs(xml[i])) i += 1
        if (i >= len) return fail(`Unclosed start tag <${tagName}>`, tagStart)
        if (xml[i] === ">") {
          i += 1
          break
        }
        if (xml.startsWith("/>", i)) {
          selfClosing = true
          i += 2
          break
        }
        const attrStart = i
        if (!isNameStartChar(xml[i]!)) {
          return fail(`Invalid attribute name in <${tagName}>`, attrStart)
        }
        i += 1
        while (i < len && isNameChar(xml[i]!)) i += 1
        const attrName = xml.slice(attrStart, i)
        if (attrs.has(attrName)) {
          return fail(`Duplicate attribute "${attrName}" on <${tagName}>`, attrStart)
        }
        attrs.add(attrName)
        while (i < len && isWs(xml[i])) i += 1
        if (i >= len || xml[i] !== "=") {
          return fail(`Expected "=" after attribute "${attrName}" on <${tagName}>`, i)
        }
        i += 1
        while (i < len && isWs(xml[i])) i += 1
        const quote = xml[i]
        if (quote !== '"' && quote !== "'") {
          return fail(`Attribute "${attrName}" on <${tagName}> must be quoted`, i)
        }
        i += 1
        const valStart = i
        while (i < len && xml[i] !== quote) {
          if (xml[i] === "<") {
            return fail(`Unescaped "<" inside attribute "${attrName}" on <${tagName}>`, i)
          }
          i += 1
        }
        if (i >= len) {
          return fail(`Unterminated attribute value for "${attrName}" on <${tagName}>`, valStart)
        }
        const entErr = checkEntities(xml.slice(valStart, i), valStart)
        if (entErr) return entErr
        i += 1
      }

      if (!selfClosing) {
        stack.push({ name: tagName, pos: tagStart })
      }
      continue
    }

    // Text node
    const textStart = i
    while (i < len && xml[i] !== "<") i += 1
    const text = xml.slice(textStart, i)
    if (stack.length === 0) {
      if (text.trim().length > 0) {
        return fail("Unexpected text content outside root element", textStart)
      }
    } else {
      if (text.includes("]]>")) {
        return fail('Character data must not contain "]]>"', textStart + text.indexOf("]]>"))
      }
      const entErr = checkEntities(text, textStart)
      if (entErr) return entErr
    }
  }

  if (stack.length > 0) {
    const unclosed = stack[stack.length - 1]!
    return fail(`Unclosed tag <${unclosed.name}>`, unclosed.pos)
  }
  if (rootCount === 0) {
    return { ok: false, message: "XML document has no root element.", line: 1, column: 1 }
  }
  return { ok: true }
}

export function assertXmlWellFormed(xml: string, part?: string): void {
  const result = validateXmlWellFormed(xml)
  if (!result.ok) {
    const prefix = part ? `Malformed XML in "${part}": ` : "Malformed XML: "
    throw new OfficeAgentError("VALIDATION_FAILED", `${prefix}${result.message ?? "invalid XML"}`, {
      data: { part, line: result.line, column: result.column },
    })
  }
}

function isProtectedOfdPathName(part: string): boolean {
  const lower = normalizeZipPath(part).toLowerCase()
  return (
    lower.startsWith("signs/") ||
    lower.includes("/signs/") ||
    lower === "signature.xml" ||
    lower.endsWith("/signature.xml") ||
    lower === "signatures.xml" ||
    lower.endsWith("/signatures.xml") ||
    lower === "signedvalue.dat" ||
    lower.endsWith("/signedvalue.dat") ||
    lower === "seal.esl" ||
    lower.endsWith("/seal.esl")
  )
}

/**
 * Detects whether a given part inside an OFD archive belongs to a signature
 * container OR is covered by any `<ofd:Reference FileRef="...">` in a
 * `Signature.xml` file.
 */
export function collectSignedOfdParts(entries: Map<string, Uint8Array>): Set<string> {
  const protectedParts = new Set<string>()
  const hasOfd = Array.from(entries.keys()).some((k) => normalizeZipPath(k).toLowerCase() === "ofd.xml")
  if (!hasOfd) return protectedParts

  for (const [rawKey, bytes] of entries) {
    const key = normalizeZipPath(rawKey)
    if (isProtectedOfdPathName(key)) {
      protectedParts.add(key.toLowerCase())
      if (key.toLowerCase().endsWith("signature.xml")) {
        const xml = decodeUtf8(bytes)
        const sigDir = dirnameZip(key)
        const docRootMatch = /^(.*?)(?:\/signs\/)/iu.exec(key)
        const docDir = docRootMatch ? docRootMatch[1]! : ""
        const refRegex = /<(?:\w+:)?Reference\b[^>]*\bFileRef\s*=\s*(?:"([^"]+)"|'([^']+)')/giu
        let match: RegExpExecArray | null
        while ((match = refRegex.exec(xml)) !== null) {
          const fileRef = (match[1] ?? match[2] ?? "").trim()
          if (!fileRef) continue
          const normRef = fileRef.replace(/\\/gu, "/")
          if (normRef.startsWith("/")) {
            protectedParts.add(normRef.slice(1).toLowerCase())
          } else {
            protectedParts.add(resolvePackageRelativePath(docDir, normRef).toLowerCase())
            protectedParts.add(resolvePackageRelativePath(sigDir, normRef).toLowerCase())
            protectedParts.add(normRef.toLowerCase())
          }
        }
      }
    }
  }
  return protectedParts
}

export function isSignedOfdPart(entries: Map<string, Uint8Array>, part: string): boolean {
  const norm = normalizeZipPath(part).toLowerCase()
  const hasOfd = Array.from(entries.keys()).some((k) => normalizeZipPath(k).toLowerCase() === "ofd.xml")
  if (!hasOfd) return false
  if (isProtectedOfdPathName(norm)) return true
  const signed = collectSignedOfdParts(entries)
  return signed.has(norm)
}

export async function rawListParts(bytes: Uint8Array): Promise<RawPartInfo[]> {
  const { entries } = parseCentralDirectory(bytes)
  const format = detectPackageFormat(entries.map((e) => e.name))
  let signedParts = new Set<string>()
  if (format === "ofd") {
    const archive = await unzipArchive(bytes)
    signedParts = collectSignedOfdParts(archive)
  }
  return entries
    .filter((entry) => !entry.name.endsWith("/"))
    .map((entry) => ({
      part: entry.name,
      size: entry.uncompressedSize,
      compressedSize: entry.compressedSize,
      method: entry.method,
      isXml: isXmlPartName(entry.name),
      protected: signedParts.has(entry.name.toLowerCase()) || (format === "ofd" && isProtectedOfdPathName(entry.name)),
    }))
}

export async function rawGet(bytes: Uint8Array, part: string): Promise<RawGetResult> {
  const safePart = assertSafeZipPartPath(part)
  const entryBytes = await readArchiveEntry(bytes, safePart)
  if (!entryBytes) {
    throw new OfficeAgentError("INVALID_PARAMS", `ZIP part "${safePart}" was not found.`)
  }
  return {
    part: safePart,
    xml: decodeUtf8(entryBytes),
    byteLength: entryBytes.byteLength,
    isXml: isXmlPartName(safePart),
  }
}

export async function rawSet(bytes: Uint8Array, input: RawSetInput): Promise<RawSetResult> {
  if (input.readOnly) {
    throw new OfficeAgentError("POLICY_DENIED", 'office/rawSet is blocked because runtime policy is readOnly.')
  }
  const safePart = assertSafeZipPartPath(input.part)

  // Check OFD signed-part protection before touching archive bytes.
  const entries = await unzipArchive(bytes)
  if (isSignedOfdPart(entries, safePart)) {
    throw new OfficeAgentError(
      "POLICY_DENIED",
      `Refusing to mutate signed/protected OFD part "${safePart}".`,
    )
  }

  let nextXml: string
  let replacedCount = 0

  if (typeof input.xml === "string") {
    if (!entries.has(safePart) && !input.allowCreate) {
      throw new OfficeAgentError("INVALID_PARAMS", `ZIP part "${safePart}" was not found.`)
    }
    nextXml = input.xml
  } else if (typeof input.find === "string" && typeof input.replace === "string") {
    if (!input.find) {
      throw new OfficeAgentError("INVALID_PARAMS", 'office/rawSet surgical patch requires non-empty "find".')
    }
    const existingBytes = entries.get(safePart)
    if (!existingBytes) {
      throw new OfficeAgentError("INVALID_PARAMS", `ZIP part "${safePart}" was not found.`)
    }
    const currentXml = decodeUtf8(existingBytes)
    const parts = currentXml.split(input.find)
    replacedCount = parts.length - 1
    if (replacedCount === 0) {
      throw new OfficeAgentError(
        "INVALID_PARAMS",
        `Surgical patch target "${input.find}" was not found in "${safePart}".`,
      )
    }
    nextXml = parts.join(input.replace)
  } else {
    throw new OfficeAgentError(
      "INVALID_PARAMS",
      'office/rawSet requires either "xml" or both "find" and "replace".',
    )
  }

  if (isXmlPartName(safePart)) {
    assertXmlWellFormed(nextXml, safePart)
  }

  const encoded = encodeUtf8(nextXml)
  const patchedBytes = await replaceArchiveEntry(bytes, safePart, encoded, {
    create: input.allowCreate === true,
  })

  return {
    bytes: patchedBytes,
    part: safePart,
    byteLength: encoded.byteLength,
    replacedCount,
  }
}
