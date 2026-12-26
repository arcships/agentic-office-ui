/**
 * Clean-room pure TypeScript ASN.1 DER decoder for GB/T 38540-2020 electronic seals (`SESeal`).
 * Extracts `SESeal -> eSealInfo -> { header, esID, property, picture{ type, data, width, height } }`.
 * Performs structural extraction ONLY — does NOT perform CA SM2/SM3 cryptographic validation.
 */

import type { OfdSealPictureType } from "./types"

export interface Asn1Node {
  tag: number
  tagClass: number
  constructed: boolean
  headerLength: number
  length: number
  offset: number
  valueOffset: number
  value: Uint8Array
  children: Asn1Node[]
}

export interface DecodedSeSeal {
  version?: number
  vid?: string
  esId?: string
  sealTypeCode?: number
  sealName?: string
  createDate?: string
  validStart?: string
  validEnd?: string
  pictureType: OfdSealPictureType
  pictureTypeRaw?: string
  pictureData?: Uint8Array
  pictureWidth?: number
  pictureHeight?: number
  signAlgOid?: string
}

const TAG_INTEGER = 0x02
const TAG_OCTET_STRING = 0x04
const TAG_OID = 0x06
const TAG_UTF8_STRING = 0x0c
const TAG_NUMERIC_STRING = 0x12
const TAG_PRINTABLE_STRING = 0x13
const TAG_IA5_STRING = 0x16
const TAG_UTC_TIME = 0x17
const TAG_GENERALIZED_TIME = 0x18
const TAG_SEQUENCE = 0x30

const MAX_ASN1_DEPTH = 16

function decodeLength(bytes: Uint8Array, offset: number): { length: number; byteCount: number } | null {
  if (offset >= bytes.length) return null
  const first = bytes[offset]
  if ((first & 0x80) === 0) {
    return { length: first, byteCount: 1 }
  }
  const numBytes = first & 0x7f
  if (numBytes === 0 || numBytes > 4 || offset + 1 + numBytes > bytes.length) {
    return null
  }
  let length = 0
  for (let i = 0; i < numBytes; i += 1) {
    length = (length << 8) | bytes[offset + 1 + i]
  }
  if (length < 0) return null
  return { length, byteCount: 1 + numBytes }
}

export function parseAsn1Der(bytes: Uint8Array, start = 0, end = bytes.length, depth = 0): Asn1Node[] {
  if (depth > MAX_ASN1_DEPTH) return []
  const nodes: Asn1Node[] = []
  let offset = start

  while (offset < end) {
    const tag = bytes[offset]
    if (tag === 0x00 && offset + 1 < end && bytes[offset + 1] === 0x00) {
      break
    }
    const lenInfo = decodeLength(bytes, offset + 1)
    if (!lenInfo) break
    const headerLength = 1 + lenInfo.byteCount
    const valueOffset = offset + headerLength
    const valueEnd = valueOffset + lenInfo.length
    if (valueEnd > end || valueEnd > bytes.length) break

    const constructed = (tag & 0x20) !== 0
    const tagClass = (tag >> 6) & 0x03
    const value = bytes.subarray(valueOffset, valueEnd)
    const children = constructed ? parseAsn1Der(bytes, valueOffset, valueEnd, depth + 1) : []

    nodes.push({
      tag,
      tagClass,
      constructed,
      headerLength,
      length: lenInfo.length,
      offset,
      valueOffset,
      value,
      children,
    })

    offset = valueEnd
  }

  return nodes
}

function readAsn1String(node: Asn1Node | undefined): string | undefined {
  if (!node) return undefined
  if (
    node.tag === TAG_UTF8_STRING ||
    node.tag === TAG_IA5_STRING ||
    node.tag === TAG_PRINTABLE_STRING ||
    node.tag === TAG_NUMERIC_STRING ||
    node.tag === TAG_UTC_TIME ||
    node.tag === TAG_GENERALIZED_TIME
  ) {
    return new TextDecoder("utf-8").decode(node.value)
  }
  if (node.tag === TAG_OCTET_STRING) {
    return new TextDecoder("utf-8").decode(node.value)
  }
  return undefined
}

function readAsn1Int(node: Asn1Node | undefined): number | undefined {
  if (!node || node.tag !== TAG_INTEGER || node.value.length === 0) return undefined
  let val = 0
  for (let i = 0; i < Math.min(node.value.length, 4); i += 1) {
    val = (val << 8) | node.value[i]
  }
  return val
}

function readAsn1Oid(node: Asn1Node | undefined): string | undefined {
  if (!node || node.tag !== TAG_OID || node.value.length === 0) return undefined
  const first = node.value[0]
  const arcs = [Math.floor(first / 40), first % 40]
  let val = 0
  for (let i = 1; i < node.value.length; i += 1) {
    const b = node.value[i]
    val = (val << 7) | (b & 0x7f)
    if ((b & 0x80) === 0) {
      arcs.push(val)
      val = 0
    }
  }
  return arcs.join(".")
}

function normalizePictureType(raw: string | undefined, data?: Uint8Array): OfdSealPictureType {
  const hint = (raw ?? "").trim().toLowerCase().replace(/^\./u, "")
  if (hint === "png" || hint === "gif" || hint === "bmp" || hint === "jpg" || hint === "jpeg" || hint === "svg" || hint === "ofd") {
    return hint
  }
  if (data && data.length >= 4) {
    if (data[0] === 0x89 && data[1] === 0x50 && data[2] === 0x4e && data[3] === 0x47) return "png"
    if (data[0] === 0x47 && data[1] === 0x49 && data[2] === 0x46) return "gif"
    if (data[0] === 0x42 && data[1] === 0x4d) return "bmp"
    if (data[0] === 0xff && data[1] === 0xd8) return "jpeg"
    if (data[0] === 0x50 && data[1] === 0x4b && data[2] === 0x03 && data[3] === 0x04) return "ofd"
  }
  return "unknown"
}

export function decodeSeSeal(bytes: Uint8Array): DecodedSeSeal | null {
  if (!bytes || bytes.length < 4) return null
  const top = parseAsn1Der(bytes)
  if (top.length === 0) return null

  const seSealNode = top[0]
  if (seSealNode.tag !== TAG_SEQUENCE || seSealNode.children.length === 0) {
    return null
  }

  const eSealInfo = seSealNode.children[0]
  if (!eSealInfo || eSealInfo.tag !== TAG_SEQUENCE || eSealInfo.children.length < 4) {
    return null
  }

  const header = eSealInfo.children[0]
  const esIdNode = eSealInfo.children[1]
  const property = eSealInfo.children[2]
  const picture = eSealInfo.children[3]

  const result: DecodedSeSeal = {
    pictureType: "unknown",
  }

  if (header?.tag === TAG_SEQUENCE) {
    result.version = readAsn1Int(header.children[1])
    result.vid = readAsn1String(header.children[2])
  }

  result.esId = readAsn1String(esIdNode)

  if (property?.tag === TAG_SEQUENCE) {
    result.sealTypeCode = readAsn1Int(property.children[0])
    result.sealName = readAsn1String(property.children[1])
    // children[2] is certList (SEQUENCE OF OCTET STRING) or certDigestList
    if (property.children.length >= 6) {
      result.createDate = readAsn1String(property.children[3])
      result.validStart = readAsn1String(property.children[4])
      result.validEnd = readAsn1String(property.children[5])
    }
  }

  if (picture?.tag === TAG_SEQUENCE) {
    const picTypeRaw = readAsn1String(picture.children[0])
    const picDataNode = picture.children[1]
    const picData = picDataNode && (picDataNode.tag === TAG_OCTET_STRING || picDataNode.constructed === false)
      ? new Uint8Array(picDataNode.value)
      : undefined
    result.pictureTypeRaw = picTypeRaw
    result.pictureData = picData
    result.pictureType = normalizePictureType(picTypeRaw, picData)
    result.pictureWidth = readAsn1Int(picture.children[2])
    result.pictureHeight = readAsn1Int(picture.children[3])
  }

  // Optional signAlgID OID at index 2 (GB/T 38540-2020) or index 1 (GM/T 0031-2014)
  for (let i = 1; i < seSealNode.children.length; i += 1) {
    const child = seSealNode.children[i]
    if (child.tag === TAG_OID) {
      result.signAlgOid = readAsn1Oid(child)
      break
    }
  }

  return result
}
